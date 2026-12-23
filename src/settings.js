/* global window, document, setTimeout, clearTimeout, navigator */
(function () {
  "use strict";

  var api = window.linggan;
  if (!api) return;

  var $ = function (id) {
    return document.getElementById(id);
  };

  var el = {
    content: $("content"),
    versionLabel: $("versionLabel"),
    aboutVersion: $("aboutVersion"),
    // 首页
    btnStartCapture: $("btnStartCapture"),
    btnStartText: $("btnStartText"),
    heroCaptureKey: $("heroCaptureKey"),
    heroTextKey: $("heroTextKey"),
    targetBadge: $("targetBadge"),
    targetName: $("targetName"),
    targetDir: $("targetDir"),
    targetNote: $("targetNote"),
    btnOpenTarget: $("btnOpenTarget"),
    btnOpenFolder: $("btnOpenFolder"),
    btnChooseTarget: $("btnChooseTarget"),
    btnNewTarget: $("btnNewTarget"),
    queueCard: $("queueCard"),
    queueBadge: $("queueBadge"),
    queueCount: $("queueCount"),
    queueTitle: $("queueTitle"),
    queueMessage: $("queueMessage"),
    queueError: $("queueError"),
    btnRetry: $("btnRetry"),
    btnQueueDetails: $("btnQueueDetails"),
    recentList: $("recentList"),
    autoLaunchDevNote: $("autoLaunchDevNote"),
    autoLaunchSwitch: $("autoLaunchSwitch"),
    prefFeedback: $("prefFeedback"),
    // 快捷键
    keyCapture: $("keyCapture"),
    keyText: $("keyText"),
    btnRecCapture: $("btnRecCapture"),
    btnRecText: $("btnRecText"),
    hotkeyFeedback: $("hotkeyFeedback"),
    // 数据
    btnRetryDetail: $("btnRetryDetail"),
    queueDetailCard: $("queueDetailCard"),
    queueDetailBadge: $("queueDetailBadge"),
    queueDetailMessage: $("queueDetailMessage"),
    queueDetailError: $("queueDetailError"),
    dataDirText: $("dataDirText"),
    targetFolderText: $("targetFolderText"),
    logPathText: $("logPathText"),
    btnOpenDataFolder: $("btnOpenDataFolder"),
    btnOpenFolderData: $("btnOpenFolderData"),
    btnOpenLog: $("btnOpenLog"),
    screenPermissionCard: $("screenPermissionCard"),
    screenPermBadge: $("screenPermBadge"),
    screenPermDesc: $("screenPermDesc"),
    btnScreenPerm: $("btnScreenPerm"),
    // 顶部提示
    hotkeyErrorBanner: $("hotkeyErrorBanner"),
    hotkeyErrorText: $("hotkeyErrorText"),
    bannerHotkeysBtn: $("bannerHotkeysBtn"),
    notice: $("notice"),
  };

  var navButtons = Array.prototype.slice.call(document.querySelectorAll(".nav-item[data-section]"));
  var sections = {
    home: $("section-home"),
    hotkeys: $("section-hotkeys"),
    data: $("section-data"),
  };
  var defaultTypeButtons = Array.prototype.slice.call(document.querySelectorAll("[data-default-type]"));

  var state = null;
  var activeSection = "home";
  var recording = null;
  var submittingHotkey = false;
  var noticeTimer = null;
  var prefFeedbackTimer = null;
  var autoLaunchBusy = false;
  var targetSwitching = false;
  var typeSwitching = false;
  var initialized = false;

  init();

  function init() {
    bind();
    api.onState(handleState);
    api.onSection(handleSection);
    api
      .getState()
      .then(handleState)
      .catch(function (err) {
        showNotice("读取设置失败：" + ((err && err.message) || "未知错误"), "error", 3500);
      });
    switchSection("home", true);
    initialized = true;
  }

  /* ------------------------------------------------------------------ */
  /* 事件绑定                                                            */
  /* ------------------------------------------------------------------ */

  function bind() {
    navButtons.forEach(function (btn) {
      btn.addEventListener("click", function () {
        switchSection(btn.getAttribute("data-section"));
      });
    });
    el.bannerHotkeysBtn.addEventListener("click", function () {
      switchSection("hotkeys");
    });

    el.btnStartCapture.addEventListener("click", function () {
      startSession("capture", el.btnStartCapture, "正在准备全屏框选…");
    });
    el.btnStartText.addEventListener("click", function () {
      startSession("text", el.btnStartText, "正在打开速记卡…");
    });

    el.btnOpenTarget.addEventListener("click", function () {
      withAction(el.btnOpenTarget, async function () {
        var res = await api.openTarget();
        if (res && res.ok === false) showNotice("打不开这份文档，请检查它是否还在原位置。", "error", 3500);
      });
    });
    el.btnOpenFolder.addEventListener("click", function () {
      withAction(el.btnOpenFolder, function () {
        return api.openFolder();
      });
    });
    el.btnChooseTarget.addEventListener("click", function () {
      chooseTarget("existing");
    });
    el.btnNewTarget.addEventListener("click", function () {
      chooseTarget("new");
    });

    el.btnRetry.addEventListener("click", function () {
      retryQueue(el.btnRetry);
    });
    el.btnRetryDetail.addEventListener("click", function () {
      retryQueue(el.btnRetryDetail);
    });
    el.btnQueueDetails.addEventListener("click", function () {
      switchSection("data");
      setTimeout(flashQueueDetail, 80);
    });

    defaultTypeButtons.forEach(function (btn) {
      btn.addEventListener("click", function () {
        setDefaultType(btn.getAttribute("data-default-type"));
      });
    });
    el.autoLaunchSwitch.addEventListener("click", function () {
      toggleAutoLaunch();
    });

    el.btnRecCapture.addEventListener("click", function () {
      toggleRecording("capture");
    });
    el.btnRecText.addEventListener("click", function () {
      toggleRecording("text");
    });
    document.addEventListener("keydown", onRecordingKeyDown, true);
    window.addEventListener("blur", function () {
      if (recording && !submittingHotkey) {
        stopRecording("已取消更改，快捷键保持不变。", "info");
      }
    });

    el.btnOpenDataFolder.addEventListener("click", function () {
      withAction(el.btnOpenDataFolder, function () {
        return api.openDataFolder();
      });
    });
    el.btnOpenFolderData.addEventListener("click", function () {
      withAction(el.btnOpenFolderData, function () {
        return api.openFolder();
      });
    });
    el.btnOpenLog.addEventListener("click", function () {
      withAction(el.btnOpenLog, async function () {
        var res = await api.openLog();
        if (res && res.ok === false) showNotice("没有找到运行日志，可能还没有产生日志。", "error", 3200);
      });
    });
    el.btnScreenPerm.addEventListener("click", function () {
      withAction(el.btnScreenPerm, function () {
        return api.openScreenPermission();
      });
    });

    // 窗口重新可见 / 焦点恢复时校准一次状态（例如对话框返回后）
    window.addEventListener("focus", function () {
      if (!initialized) return;
      api
        .getState()
        .then(handleState)
        .catch(function () {});
    });
  }

  function withAction(btn, fn) {
    if (!btn) return;
    if (btn.disabled) return;
    btn.disabled = true;
    Promise.resolve()
      .then(fn)
      .catch(function (err) {
        showNotice((err && err.message) || "操作没有成功，请再试一次。", "error", 3500);
      })
      .finally(function () {
        btn.disabled = false;
      });
  }

  function startSession(kind, btn, hintText) {
    if (!btn || btn.disabled) return;
    btn.disabled = true;
    showNotice(hintText, "info", 1600);
    api
      .startSession(kind)
      .then(function (res) {
        btn.disabled = false;
        if (res && res.ok === false) {
          showNotice((res.error || "没能打开记录窗口，请稍后再试。"), "error", 3200);
        }
      })
      .catch(function (err) {
        btn.disabled = false;
        showNotice("没能打开记录窗口：" + ((err && err.message) || "未知错误"), "error", 3500);
      });
  }

  async function chooseTarget(mode) {
    if (targetSwitching) return;
    targetSwitching = true;
    try {
      var res = await api.chooseTarget(mode);
      if (res && res.ok) {
        showNotice(mode === "new" ? "已新建并切换到这份文档" : "已切换写入文档", "success", 2400);
      } else if (res && !res.cancelled && res.error) {
        showNotice(res.error, "error", 4200);
      }
    } catch (err) {
      showNotice("切换文档失败：" + ((err && err.message) || "未知错误"), "error", 3800);
    } finally {
      targetSwitching = false;
    }
  }

  async function setDefaultType(type) {
    if (!state || typeSwitching) return;
    typeSwitching = true;
    try {
      var res = await api.setDefaultType(type === "idea" ? "idea" : "bug");
      if (res && res.ok === false) {
        showPrefFeedback(res.error || "没能保存默认类型，请再试一次。", "error");
      }
    } catch (err) {
      showPrefFeedback("没能保存默认类型：" + ((err && err.message) || "未知错误"), "error");
    } finally {
      typeSwitching = false;
    }
  }

  async function toggleAutoLaunch() {
    if (!state || autoLaunchBusy) return;
    autoLaunchBusy = true;
    el.autoLaunchSwitch.disabled = true;
    var want = !state.autoLaunch;
    try {
      var res = await api.setAutoLaunch(want);
      if (!res || !res.ok) {
        showPrefFeedback((res && res.error) || "没能修改开机启动设置，请再试一次。", "error");
      } else if (res.devNote) {
        showPrefFeedback("已记住这项设置；打包成正式应用后，开机自启才会真正生效。", "info");
      } else {
        showPrefFeedback("", "info");
      }
    } catch (err) {
      showPrefFeedback("没能修改开机启动设置：" + ((err && err.message) || "未知错误"), "error");
    } finally {
      autoLaunchBusy = false;
      el.autoLaunchSwitch.disabled = false;
      if (state) renderPrefs(state);
    }
  }

  async function retryQueue(btn) {
    if (!btn || btn.disabled) return;
    btn.disabled = true;
    try {
      var res = await api.retry();
      if (res && res.state) handleState(res.state);
      showNotice("已重试写入，结果会显示在队列状态里", "info", 2200);
    } catch (err) {
      showNotice("重试失败：" + ((err && err.message) || "未知错误"), "error", 3600);
    } finally {
      if (state) renderQueue(state);
    }
  }

  /* ------------------------------------------------------------------ */
  /* 状态 -> 页面                                                        */
  /* ------------------------------------------------------------------ */

  function handleState(next) {
    if (!next) return;
    state = next;
    document.body.classList.toggle("darwin", state.platform === "darwin");
    renderHeader(state);
    renderHero(state);
    renderTarget(state);
    renderQueue(state);
    renderRecent(state);
    renderPrefs(state);
    renderHotkeys(state);
    renderData(state);
    renderPermission(state);
    renderHotkeyError(state);
  }

  function handleSection(section) {
    var map = {
      home: "home",
      main: "home",
      target: "home",
      hotkeys: "hotkeys",
      data: "data",
      queue: "data",
    };
    var target = map[section] || "home";
    switchSection(target);
    if (section === "queue") {
      setTimeout(flashQueueDetail, 160);
    }
  }

  function switchSection(id, silent) {
    if (!sections[id]) id = "home";
    if (!silent && recording) stopRecording(null);
    activeSection = id;
    Object.keys(sections).forEach(function (key) {
      sections[key].classList.toggle("active", key === id);
    });
    navButtons.forEach(function (btn) {
      var on = btn.getAttribute("data-section") === id;
      btn.classList.toggle("active", on);
      if (on) btn.setAttribute("aria-current", "page");
      else btn.removeAttribute("aria-current");
    });
    if (el.content) el.content.scrollTop = 0;
  }

  function flashQueueDetail() {
    if (!el.queueDetailCard) return;
    el.queueDetailCard.classList.remove("flash");
    void el.queueDetailCard.offsetWidth;
    el.queueDetailCard.classList.add("flash");
    el.queueDetailCard.scrollIntoView({ block: "start", behavior: "smooth" });
  }

  /* ------------------------------------------------------------------ */
  /* 渲染                                                                */
  /* ------------------------------------------------------------------ */

  function renderHeader(st) {
    var version = st.version || "0.1.2";
    el.versionLabel.textContent = "灵感大王 v" + version;
    el.aboutVersion.textContent = "v" + version;
  }

  function renderHotkeyError(st) {
    if (st.hotkeyError) {
      el.hotkeyErrorText.textContent = st.hotkeyError;
      el.hotkeyErrorBanner.hidden = false;
    } else {
      el.hotkeyErrorBanner.hidden = true;
    }
  }

  function renderHero(st) {
    var hk = st.hotkeys || {};
    el.heroCaptureKey.textContent = prettyAcc(hk.capture) || "未设置";
    el.heroTextKey.textContent = prettyAcc(hk.text) || "未设置";
  }

  function renderTarget(st) {
    var name = st.targetName || "灵感与问题记录.docx";
    el.targetName.textContent = name;
    el.targetName.title = st.targetPath || name;
    el.targetDir.textContent = st.targetDir || "";
    el.targetDir.title = st.targetPath || "";
    if (st.targetExists) {
      setBadge(el.targetBadge, "可写入", "ok");
      el.targetNote.textContent = "每条记录都会追加到这份文档的末尾，原有内容不会被动。点击「换一份…」可以追加到已有的 .docx。";
    } else {
      setBadge(el.targetBadge, "找不到文档", "warn");
      el.targetNote.textContent = "原位置暂时找不到这份文档。请把它放回上面的位置，或换一份已有文档、新建一份。";
    }
  }

  function setBadge(node, text, tone) {
    if (!node) return;
    node.className = "badge " + tone;
    node.innerHTML = "";
    var i = document.createElement("i");
    var span = document.createElement("span");
    span.textContent = text;
    node.appendChild(i);
    node.appendChild(span);
  }

  function queueView(st) {
    var q = st.queue || {};
    var pending = Number(st.pendingCount) || 0;
    var errMsg = q.error && q.error.message ? q.error.message : "";
    var stateName = q.state || "idle";
    var view = {
      count: pending,
      tone: "ok",
      badge: "空闲",
      title: "没有待写记录",
      message: "保存后会马上追加进文档。遇到 Word 正打开着这份文档，也会等你关掉后自动补写。",
      error: "",
      canRetry: false,
    };
    if (stateName === "writing") {
      view.tone = "neutral";
      view.badge = "正在写入";
      view.title = "正在追加进文档…";
      view.message = q.message || "通常只需要一两秒，请不要关闭应用。";
      view.canRetry = false;
    } else if (stateName === "waiting-lock") {
      view.tone = "warn";
      view.badge = "等文档关闭";
      view.title = "文档正被占用";
      view.message = q.message || "请先关闭正在打开这份文档的 Word / WPS，关闭后会自动补写，不需要重新记录。";
      view.canRetry = true;
    } else if (stateName === "error") {
      view.tone = "error";
      view.badge = "写入暂停";
      view.title = "有记录还没写进去";
      view.message = "记录已安全保存在本机队列里，不会丢失。排查后可以点「重试写入」。";
      view.error = errMsg || q.message || "写入遇到未知错误，请重试或查看日志。";
      view.canRetry = true;
    } else if (pending > 0) {
      view.tone = "warn";
      view.badge = "待写入";
      view.title = "有 " + pending + " 条记录等着写进文档";
      view.message = q.message || "保存后会马上追加进文档。也可以点「重试写入」马上处理。";
      view.canRetry = true;
    }
    return view;
  }

  function renderQueue(st) {
    var view = queueView(st);
    el.queueCount.textContent = String(view.count);
    el.queueTitle.textContent = view.title;
    el.queueMessage.textContent = view.message;
    setBadge(el.queueBadge, view.badge, view.tone);
    el.queueError.hidden = !view.error;
    el.queueError.textContent = view.error || "";
    el.btnRetry.disabled = !view.canRetry;

    setBadge(el.queueDetailBadge, view.badge, view.tone);
    if (view.count > 0) {
      el.queueDetailMessage.textContent = view.title + "。" + (view.error || view.message);
    } else {
      el.queueDetailMessage.textContent = view.message;
    }
    el.queueDetailError.hidden = !view.error;
    el.queueDetailError.textContent = view.error || "";
    el.btnRetryDetail.disabled = !view.canRetry;
    el.queueCard.dataset.tone = view.tone;
  }

  function renderRecent(st) {
    var list = Array.isArray(st.recent) ? st.recent : [];
    el.recentList.innerHTML = "";
    if (!list.length) {
      var empty = document.createElement("div");
      empty.className = "recent-empty";
      var mark = document.createElement("span");
      mark.className = "empty-mark";
      mark.textContent = "✦";
      var text = document.createElement("span");
      text.textContent = "还没有记录。按下热键，开始记下第一条吧。";
      empty.appendChild(mark);
      empty.appendChild(text);
      el.recentList.appendChild(empty);
      return;
    }
    list.slice(0, 5).forEach(function (item) {
      var row = document.createElement("div");
      row.className = "recent-item";
      var type = item.type === "idea" ? "idea" : "bug";
      var tag = document.createElement("span");
      tag.className = "recent-type " + type;
      tag.textContent = type === "idea" ? "灵感" : "问题";
      var body = document.createElement("div");
      body.className = "recent-body";
      var snip = document.createElement("div");
      snip.className = "recent-snip";
      snip.textContent = item.snippet || (type === "idea" ? "（未写文字）" : "（仅截图）");
      var meta = document.createElement("div");
      meta.className = "recent-meta";
      var time = document.createElement("span");
      time.textContent = formatTime(item.createdAt);
      meta.appendChild(time);
      if (item.targetName) {
        var target = document.createElement("span");
        target.textContent = "→ " + item.targetName;
        meta.appendChild(target);
      }
      body.appendChild(snip);
      body.appendChild(meta);
      row.appendChild(tag);
      row.appendChild(body);
      el.recentList.appendChild(row);
    });
  }

  function renderPrefs(st) {
    var isIdea = st.lastType === "idea";
    defaultTypeButtons.forEach(function (btn) {
      var value = btn.getAttribute("data-default-type");
      btn.setAttribute("aria-pressed", String((value === "idea") === isIdea));
    });
    el.autoLaunchSwitch.setAttribute("aria-checked", String(!!st.autoLaunch));
    el.autoLaunchDevNote.hidden = !!st.isPackaged;
  }

  function showPrefFeedback(text, tone) {
    if (prefFeedbackTimer) {
      clearTimeout(prefFeedbackTimer);
      prefFeedbackTimer = null;
    }
    if (!text) {
      el.prefFeedback.hidden = true;
      el.prefFeedback.textContent = "";
      return;
    }
    el.prefFeedback.hidden = false;
    el.prefFeedback.className = "inline-feedback " + (tone || "info");
    el.prefFeedback.textContent = text;
    prefFeedbackTimer = setTimeout(function () {
      el.prefFeedback.hidden = true;
      prefFeedbackTimer = null;
    }, 6000);
  }

  function renderData(st) {
    el.dataDirText.textContent = st.userData || "—";
    el.targetFolderText.textContent = st.targetDir || "—";
    el.logPathText.textContent = st.logPath || "—";
  }

  function renderPermission(st) {
    if (st.platform !== "darwin") {
      el.screenPermissionCard.hidden = true;
      return;
    }
    el.screenPermissionCard.hidden = false;
    var p = st.screenPermission || "not-determined";
    if (p === "granted") {
      setBadge(el.screenPermBadge, "已允许", "ok");
      el.screenPermDesc.textContent = "已获得屏幕录制权限。按下框选热键即可直接框选。";
    } else if (p === "denied") {
      setBadge(el.screenPermBadge, "未允许", "error");
      el.screenPermDesc.textContent =
        "macOS 还没有允许录屏。请到「系统设置 → 隐私与安全性 → 屏幕与系统音频录制」里打开「灵感大王」，然后重新按框选热键。修改权限后通常需要重启应用才能生效。";
    } else if (p === "restricted") {
      setBadge(el.screenPermBadge, "受系统限制", "warn");
      el.screenPermDesc.textContent = "屏幕录制被系统策略限制，可能无法框选。请检查「屏幕使用时间」或设备管理策略。";
    } else {
      setBadge(el.screenPermBadge, "首次使用时询问", "warn");
      el.screenPermDesc.textContent =
        "第一次按下框选热键时，系统会询问是否允许读取屏幕画面；允许后需要重新按一次热键。也可以先点下面到系统设置里开启。";
    }
  }

  /* ------------------------------------------------------------------ */
  /* 快捷键显示                                                          */
  /* ------------------------------------------------------------------ */

  function accTokens(acc) {
    var parts = String(acc || "")
      .split("+")
      .map(function (s) {
        return s.trim();
      })
      .filter(Boolean);
    var key = parts.length ? parts.pop() : "";
    var mac = state && state.platform === "darwin";
    var map = mac
      ? { Control: "⌃", Alt: "⌥", Shift: "⇧", Command: "⌘", Super: "⌘" }
      : { Control: "Ctrl", Alt: "Alt", Shift: "Shift", Command: "Win", Super: "Win" };
    return {
      mods: parts.map(function (m) {
        return map[m] || m;
      }),
      key: key,
    };
  }

  function prettyAcc(acc) {
    var t = accTokens(acc);
    if (!t.key) return "";
    var mac = state && state.platform === "darwin";
    return mac ? t.mods.join("") + t.key : t.mods.concat([t.key]).join("+");
  }

  function renderKeycaps(container, acc) {
    container.innerHTML = "";
    var t = accTokens(acc);
    if (!t.key) return;
    t.mods.forEach(function (mod) {
      var span = document.createElement("span");
      span.className = "keycap";
      span.textContent = mod;
      container.appendChild(span);
    });
    var key = document.createElement("span");
    key.className = "keycap main";
    key.textContent = t.key;
    container.appendChild(key);
  }

  function renderHotkeys(st) {
    if (recording || submittingHotkey) {
      updateRecordingUi();
      return;
    }
    renderKeycaps(el.keyCapture, st.hotkeys && st.hotkeys.capture);
    renderKeycaps(el.keyText, st.hotkeys && st.hotkeys.text);
    el.btnRecCapture.textContent = "更改";
    el.btnRecText.textContent = "更改";
    el.btnRecCapture.classList.remove("recording");
    el.btnRecText.classList.remove("recording");
    el.keyCapture.classList.remove("recording");
    el.keyText.classList.remove("recording");
    el.btnRecCapture.disabled = false;
    el.btnRecText.disabled = false;
    el.btnRecCapture.setAttribute(
      "aria-label",
      "更改框选记录快捷键，当前为 " + (prettyAcc(st.hotkeys && st.hotkeys.capture) || "未设置")
    );
    el.btnRecText.setAttribute(
      "aria-label",
      "更改随手记快捷键，当前为 " + (prettyAcc(st.hotkeys && st.hotkeys.text) || "未设置")
    );
  }

  function setHotkeyFeedback(text, tone) {
    if (!text) {
      el.hotkeyFeedback.hidden = true;
      el.hotkeyFeedback.textContent = "";
      return;
    }
    el.hotkeyFeedback.hidden = false;
    el.hotkeyFeedback.className = "inline-feedback " + (tone || "info");
    el.hotkeyFeedback.textContent = text;
  }

  function updateRecordingUi() {
    var pairs = [
      ["capture", el.keyCapture, el.btnRecCapture],
      ["text", el.keyText, el.btnRecText],
    ];
    pairs.forEach(function (pair) {
      var which = pair[0];
      var container = pair[1];
      var btn = pair[2];
      var isRecording = recording === which;
      var disabled = submittingHotkey && isRecording;
      btn.disabled = disabled;
      container.classList.toggle("recording", isRecording);
      btn.classList.toggle("recording", isRecording);
      if (isRecording) {
        container.innerHTML = "";
        var span = document.createElement("span");
        span.textContent = submittingHotkey ? "正在检查…" : "请按下新的组合键…";
        container.appendChild(span);
        btn.textContent = submittingHotkey ? "保存中…" : "取消";
      } else {
        btn.textContent = "更改";
        renderKeycaps(container, state && state.hotkeys ? state.hotkeys[which] : "");
      }
    });
  }

  function toggleRecording(which) {
    if (submittingHotkey) return;
    if (recording === which) {
      stopRecording("已取消更改，快捷键保持不变。", "info");
      return;
    }
    recording = which;
    var isMac = state && state.platform === "darwin";
    setHotkeyFeedback(
      "正在录制" +
        (which === "capture" ? "「框选记录」" : "「随手记」") +
        "：请直接按下新的组合键（至少一个修饰键" +
        (isMac ? "，可用 ⌘" : "") +
        "），按 Esc 取消。",
      "recording"
    );
    updateRecordingUi();
  }

  function stopRecording(message, tone) {
    if (submittingHotkey) return;
    recording = null;
    if (state) renderHotkeys(state);
    else updateRecordingUi();
    if (message) setHotkeyFeedback(message, tone || "info");
    else setHotkeyFeedback("", "info");
  }

  function mainKeyFromEvent(e) {
    var code = e.code || "";
    if (/^Key[A-Z]$/.test(code)) return code.slice(3);
    if (/^Digit[0-9]$/.test(code)) return code.slice(5);
    if (/^F([1-9]|1[0-9]|2[0-4])$/.test(e.key || "")) return e.key;
    return null;
  }

  function onRecordingKeyDown(e) {
    if (!recording || submittingHotkey) return;
    e.preventDefault();
    e.stopPropagation();
    if (e.repeat) return;
    if (e.key === "Escape") {
      stopRecording("已取消更改，快捷键保持不变。", "info");
      return;
    }
    var modifierKeys = [
      "Shift",
      "Control",
      "Alt",
      "Meta",
      "AltGraph",
      "CapsLock",
      "OS",
      "Fn",
      "Dead",
      "Unidentified",
    ];
    if (modifierKeys.indexOf(e.key) !== -1) return;
    var mainKey = mainKeyFromEvent(e);
    if (!mainKey) {
      setHotkeyFeedback("主键只支持 A–Z、0–9 或 F1–F24，请换一个再按。", "error");
      return;
    }
    var isMac = state && state.platform === "darwin";
    var mods = [];
    if (e.ctrlKey) mods.push("Control");
    if (e.altKey) mods.push("Alt");
    if (e.shiftKey) mods.push("Shift");
    if (e.metaKey && isMac) mods.push("Command");
    if (!mods.length) {
      setHotkeyFeedback(
        "请至少按住一个修饰键（Ctrl / Alt / Shift" + (isMac ? " / ⌘" : "") + "）再按 " + mainKey + "。",
        "error"
      );
      return;
    }
    var acc = mods.concat([mainKey]).join("+");
    var which = recording;
    submittingHotkey = true;
    updateRecordingUi();
    setHotkeyFeedback("正在保存并检查是否被其他程序占用…", "recording");
    api
      .setHotkeys(Object.assign({}, state.hotkeys, { [which]: acc }))
      .then(function (res) {
        submittingHotkey = false;
        recording = null;
        if (state) renderHotkeys(state);
        if (res && res.ok) {
          setHotkeyFeedback("已保存：" + prettyAcc(acc) + "。新快捷键已经立即生效。", "success");
          showNotice("快捷键已更新", "success", 2000);
        } else {
          setHotkeyFeedback((res && res.error) || "没能设置这组快捷键，请再试一次。", "error");
        }
      })
      .catch(function (err) {
        submittingHotkey = false;
        recording = null;
        if (state) renderHotkeys(state);
        setHotkeyFeedback("设置快捷键时出错：" + ((err && err.message) || "未知错误"), "error");
      });
  }

  /* ------------------------------------------------------------------ */
  /* 工具                                                                */
  /* ------------------------------------------------------------------ */

  function showNotice(text, tone, duration) {
    if (!text) return;
    el.notice.textContent = text;
    el.notice.className = "notice " + (tone || "info");
    el.notice.hidden = false;
    el.notice.style.animation = "none";
    void el.notice.offsetWidth;
    el.notice.style.animation = "";
    if (noticeTimer) clearTimeout(noticeTimer);
    noticeTimer = setTimeout(function () {
      el.notice.hidden = true;
      noticeTimer = null;
    }, duration || 2300);
  }

  function formatTime(value) {
    if (!value) return "";
    var d = new Date(value);
    if (isNaN(d.getTime())) return "";
    var now = new Date();
    var two = function (n) {
      return n < 10 ? "0" + n : String(n);
    };
    var hm = two(d.getHours()) + ":" + two(d.getMinutes());
    var sameDay =
      d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth() && d.getDate() === now.getDate();
    if (sameDay) return "今天 " + hm;
    if (d.getFullYear() === now.getFullYear()) return d.getMonth() + 1 + " 月 " + d.getDate() + " 日 " + hm;
    return d.getFullYear() + " 年 " + (d.getMonth() + 1) + " 月 " + d.getDate() + " 日";
  }
})();
