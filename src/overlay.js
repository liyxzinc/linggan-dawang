/* global window, document, Image, requestAnimationFrame, setTimeout, clearTimeout */
(function () {
  "use strict";

  var api = window.linggan;
  if (!api) return;

  var $ = function (id) {
    return document.getElementById(id);
  };

  var el = {
    stage: $("stage"),
    bg: $("bg"),
    canvas: $("annCanvas"),
    selection: $("selection"),
    idleHint: $("idleHint"),
    idleTitle: $("idleTitle"),
    toolbar: $("toolbar"),
    bottomHint: $("bottomHint"),
    inlineText: $("inlineText"),
    card: $("card"),
    cardHead: document.querySelector("#card .card-head"),
    cardModeLabel: $("cardModeLabel"),
    tabBug: $("tabBug"),
    tabIdea: $("tabIdea"),
    noteInput: $("noteInput"),
    noteHint: $("noteHint"),
    noteCount: $("noteCount"),
    locInput: $("locInput"),
    targetName: $("targetName"),
    btnChangeTarget: $("btnChangeTarget"),
    cardError: $("cardError"),
    btnSave: $("btnSave"),
    saveLabel: $("saveLabel"),
    btnUndo: $("btnUndo"),
    btnReselect: $("btnReselect"),
    selectionSize: $("selectionSize"),
    btnCancel: $("btnCancel"),
    floatMsg: $("floatMsg"),
  };

  var ctx = el.canvas.getContext("2d");
  var toolButtons = Array.prototype.slice.call(document.querySelectorAll(".toolbar .tool"));

  var COLORS = {
    arrow: "#d6482a",
    arrowHalo: "rgba(255,255,255,.92)",
    rectHalo: "rgba(255,255,255,.9)",
    highlight: "rgba(255,208,77,.42)",
    highlightHalo: "rgba(255,255,255,.35)",
    textBg: "rgba(255,227,163,.98)",
    textInk: "#2a1d12",
  };

  var state = {
    mode: null,
    ready: false,
    image: null,
    viewportW: 0,
    viewportH: 0,
    selection: null,
    annotations: [],
    history: [],
    activeTool: null,
    selDrag: null,
    annDrag: null,
    inline: null,
    type: "bug",
    targetName: "",
    targetPath: "",
    saving: false,
    cancelled: false,
    escapeUntil: 0,
    platform: "",
    initialized: false,
  };

  var floatTimer = null;
  var renderQueued = false;
  var resizeQueued = false;
  var cardDrag = null;
  var imeFloating = false;

  init();

  function init() {
    bindEvents();
    api.onState(handleState);
    api.onInit(handleInit);
  }

  /* ------------------------------------------------------------------ */
  /* 初始化                                                              */
  /* ------------------------------------------------------------------ */

  async function handleInit(init) {
    if (state.initialized || !init) return;
    state.initialized = true;
    state.mode = init.mode === "text" ? "text" : "capture";
    state.platform = init.platform || "";
    state.type = init.defaultType === "idea" ? "idea" : init.mode === "text" ? "idea" : "bug";
    state.targetName = init.targetName || "灵感与问题记录.docx";
    state.targetPath = init.targetPath || "";
    updateTargetDom();
    el.locInput.value = init.lastLocation || "";
    el.noteInput.value = "";
    document.body.classList.toggle("text-mode", state.mode === "text");
    el.cardModeLabel.textContent = state.mode === "text" ? "纯文字" : "框选记录";
    setType(state.type, true);
    updateNoteMeta();
    el.card.hidden = true;
    el.toolbar.hidden = true;
    el.idleHint.hidden = true;
    el.bottomHint.hidden = true;
    el.selection.hidden = true;

    try {
      if (state.mode === "capture") {
        await setupCapture(init);
      } else {
        setupText();
      }
    } catch (err) {
      api.log && api.log("overlay init failed: " + (err && err.message ? err.message : String(err)));
      cancelNow();
    }
  }

  function setupCapture(init) {
    return new Promise(function (resolve, reject) {
      var img = new Image();
      img.onload = function () {
        try {
          state.image = img;
          el.bg.src = init.imageDataUrl;
          el.bg.hidden = false;
          el.canvas.hidden = false;
          state.viewportW = window.innerWidth;
          state.viewportH = window.innerHeight;
          el.canvas.width = img.naturalWidth;
          el.canvas.height = img.naturalHeight;
          autoGrowNote();
          el.idleTitle.textContent = "拖动鼠标，框出要记下的画面";
          el.idleHint.hidden = false;
          syncToolbar();
          render();
          state.ready = true;
          requestAnimationFrame(function () {
            api.ready && api.ready();
          });
          resolve();
        } catch (err) {
          reject(err);
        }
      };
      img.onerror = function () {
        reject(new Error("无法载入屏幕画面"));
      };
      img.src = init.imageDataUrl;
    });
  }

  function setupText() {
    el.card.hidden = false;
    autoGrowNote();
    state.ready = true;
    requestAnimationFrame(function () {
      resizeTextNow();
      api.ready && api.ready();
      setTimeout(focusNoteIfIdle, 60);
      setTimeout(focusNoteIfIdle, 240);
    });
  }

  function focusNoteIfIdle() {
    if (state.mode !== "text" || state.saving || state.inline) return;
    var ae = document.activeElement;
    if (!ae || ae === document.body || ae === el.card) {
      el.noteInput.focus();
    }
  }

  function handleState(next) {
    if (!next) return;
    if (next.targetName) state.targetName = next.targetName;
    if (next.targetPath) state.targetPath = next.targetPath;
    updateTargetDom();
  }

  function updateTargetDom() {
    el.targetName.textContent = state.targetName || "灵感与问题记录.docx";
    el.targetName.title = state.targetPath
      ? state.targetPath + "\n点击“更改”可以换一份文档"
      : "点击“更改”可以换一份文档";
  }

  /* ------------------------------------------------------------------ */
  /* 事件绑定                                                            */
  /* ------------------------------------------------------------------ */

  function bindEvents() {
    el.stage.addEventListener("pointerdown", onPointerDown);
    window.addEventListener("pointermove", onPointerMove);
    window.addEventListener("pointerup", onPointerUp);
    window.addEventListener("pointercancel", onPointerCancel);
    el.stage.addEventListener("contextmenu", function (e) {
      e.preventDefault();
    });
    window.addEventListener("resize", function () {
      if (state.mode === "text") {
        scheduleTextResize();
      } else if (state.mode === "capture" && state.image) {
        state.viewportW = window.innerWidth;
        state.viewportH = window.innerHeight;
        render();
        keepCardOnScreen();
      }
    });

    toolButtons.forEach(function (btn) {
      btn.addEventListener("click", function () {
        setTool(btn.getAttribute("data-tool"));
        btn.blur();
      });
    });

    el.btnUndo.addEventListener("click", function () {
      undo();
      el.btnUndo.blur();
    });
    el.btnReselect.addEventListener("click", function () {
      startReselect();
    });
    el.btnCancel.addEventListener("click", function () {
      cancelNow();
    });

    el.tabBug.addEventListener("click", function () {
      setType("bug");
      clearError();
      el.tabBug.blur();
      el.noteInput.focus();
    });
    el.tabIdea.addEventListener("click", function () {
      setType("idea");
      clearError();
      el.tabIdea.blur();
      el.noteInput.focus();
    });

    el.noteInput.addEventListener("input", function () {
      clearError();
      autoGrowNote();
      updateNoteMeta();
      if (state.mode === "text") scheduleTextResize();
    });
    el.locInput.addEventListener("input", function () {
      clearError();
    });
    el.noteInput.addEventListener("keydown", function (e) {
      if (e.key === "Enter" && !e.shiftKey && !e.isComposing && e.keyCode !== 229) {
        e.preventDefault();
        saveCurrent();
      }
    });
    el.locInput.addEventListener("keydown", function (e) {
      if (e.key === "Enter" && !e.isComposing && e.keyCode !== 229) {
        e.preventDefault();
        saveCurrent();
      }
    });

    el.inlineText.addEventListener("keydown", function (e) {
      if (e.isComposing || e.keyCode === 229) return;
      if (e.key === "Enter") {
        e.preventDefault();
        e.stopPropagation();
        commitInline();
      } else if (e.key === "Escape") {
        e.preventDefault();
        e.stopPropagation();
        cancelInline();
      }
    });
    el.inlineText.addEventListener("blur", function () {
      if (state.inline) commitInline();
    });

    el.btnSave.addEventListener("click", function () {
      saveCurrent();
      el.btnSave.blur();
    });
    el.btnChangeTarget.addEventListener("click", function () {
      el.locInput.blur();
      el.noteInput.blur();
      api.chooseTarget && api.chooseTarget();
    });

    window.addEventListener("keydown", onKeyDown);
    window.addEventListener("focus", focusNoteIfIdle);

    // 速记卡拖动（仅框选模式；纯文字小窗沿用系统原生的标题栏拖动）
    el.cardHead.addEventListener("pointerdown", onCardDragStart);
    el.cardHead.addEventListener("lostpointercapture", endCardDrag);
    window.addEventListener("pointermove", onCardDragMove);
    window.addEventListener("pointerup", endCardDrag);
    window.addEventListener("pointercancel", endCardDrag);

    // macOS 输入法候选窗：光标在文字控件里时通知主进程降低蒙层窗口层级
    document.addEventListener("focusin", syncImeMode);
    document.addEventListener("focusout", scheduleImeModeSync);
  }

  /* ---------- 速记卡：按住标题拖动 ---------- */

  function clampCardPosition(left, top) {
    var vw = window.innerWidth;
    var vh = window.innerHeight;
    var w = el.card.offsetWidth;
    var h = el.card.offsetHeight;
    var maxLeft = Math.max(8, vw - w - 8);
    var maxTop = Math.max(8, vh - h - 8);
    return {
      left: Math.min(maxLeft, Math.max(8, left)),
      top: Math.min(maxTop, Math.max(8, top)),
    };
  }

  function keepCardOnScreen() {
    if (state.mode !== "capture" || !el.card || el.card.hidden) return;
    if (!el.card.style.left) return;
    var rect = el.card.getBoundingClientRect();
    var p = clampCardPosition(rect.left, rect.top);
    el.card.style.left = p.left + "px";
    el.card.style.top = p.top + "px";
    el.card.style.right = "auto";
  }

  function onCardDragStart(e) {
    if (state.mode !== "capture" || state.saving || state.cancelled) return;
    if (e.button !== 0) return;
    if (e.target && e.target.closest && e.target.closest("button, a, input, textarea, select, #inlineText")) {
      return;
    }
    if (state.inline) commitInline();
    // 先让输入框失焦，输入法候选栏随之收起，蒙层回到 screen-saver 级
    el.noteInput.blur();
    el.locInput.blur();
    e.preventDefault();
    e.stopPropagation();
    var rect = el.card.getBoundingClientRect();
    cardDrag = {
      pointerId: e.pointerId,
      startX: e.clientX,
      startY: e.clientY,
      left: rect.left,
      top: rect.top,
    };
    el.card.style.animation = "none";
    el.card.style.right = "auto";
    el.card.style.left = rect.left + "px";
    el.card.style.top = rect.top + "px";
    el.card.classList.add("dragging");
    try {
      el.cardHead.setPointerCapture(e.pointerId);
    } catch (err) {
      /* 忽略：窗口失焦等情况下可能无法捕获，窗口内仍可继续拖 */
    }
  }

  function onCardDragMove(e) {
    if (!cardDrag || e.pointerId !== cardDrag.pointerId) return;
    e.preventDefault();
    var p = clampCardPosition(
      cardDrag.left + (e.clientX - cardDrag.startX),
      cardDrag.top + (e.clientY - cardDrag.startY)
    );
    el.card.style.left = p.left + "px";
    el.card.style.top = p.top + "px";
  }

  function endCardDrag(e) {
    if (!cardDrag) return;
    if (e && e.pointerId !== undefined && e.pointerId !== cardDrag.pointerId) return;
    var id = cardDrag.pointerId;
    cardDrag = null;
    el.card.classList.remove("dragging");
    try {
      if (el.cardHead.hasPointerCapture(id)) el.cardHead.releasePointerCapture(id);
    } catch (err) {
      /* ignore */
    }
  }

  /* ---------- macOS 输入法候选窗：窗口层级 ---------- */

  function isTextControl(node) {
    return node === el.noteInput || node === el.locInput || node === el.inlineText;
  }

  function syncImeMode() {
    if (state.mode !== "capture" || state.platform !== "darwin") return;
    var active = isTextControl(document.activeElement);
    if (imeFloating === active) return;
    imeFloating = active;
    if (api.setImeMode) api.setImeMode(active);
  }

  function scheduleImeModeSync() {
    // focusout 时 activeElement 还没切到下一个控件，等本帧结束再判断
    setTimeout(syncImeMode, 0);
  }

  function onKeyDown(e) {
    if (state.saving || state.cancelled) return;
    var ae = document.activeElement;
    if (ae === el.inlineText) return;
    // 正在使用输入法拼写时，Esc / Enter / 数字 / 字母都先交给输入法处理
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === "Escape") {
      e.preventDefault();
      handleEscape(ae);
      return;
    }
    if (e.key === "Enter") {
      if (e.isComposing) return;
      if (ae === el.noteInput || ae === el.locInput) return;
      if (ae && ae.closest && ae.closest("button")) return;
      e.preventDefault();
      saveCurrent();
      return;
    }
    if (ae === el.noteInput || ae === el.locInput) return;
    if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key.toLowerCase() === "z") {
      e.preventDefault();
      undo();
      return;
    }
    if (e.metaKey || e.ctrlKey || e.altKey) return;
    var k = e.key.toLowerCase();
    if (state.mode === "capture") {
      var map = { a: "arrow", r: "rect", t: "text", h: "highlight", m: "mosaic" };
      if (map[k]) {
        e.preventDefault();
        setTool(map[k]);
        return;
      }
    }
    if (k === "1") {
      e.preventDefault();
      setType("bug");
      clearError();
      el.noteInput.focus();
    } else if (k === "2") {
      e.preventDefault();
      setType("idea");
      clearError();
      el.noteInput.focus();
    }
  }

  function handleEscape(ae) {
    if (state.inline) {
      cancelInline();
      return;
    }
    if (ae === el.noteInput || ae === el.locInput) {
      if (!hasContent()) {
        cancelNow();
        return;
      }
      ae.blur();
      armEscape();
      return;
    }
    if (state.mode === "capture") {
      if (state.selDrag) {
        abortSelectionDrag();
        return;
      }
      if (state.annDrag) {
        state.annDrag = null;
        render();
        return;
      }
      if (state.activeTool) {
        setTool(null);
        showFloat("已退出标注工具");
        return;
      }
    }
    if (!hasContent()) {
      cancelNow();
      return;
    }
    if (Date.now() < state.escapeUntil) {
      cancelNow();
      return;
    }
    armEscape();
  }

  function armEscape() {
    state.escapeUntil = Date.now() + 2200;
    showFloat("再按一次 Esc 放弃这条记录");
  }

  function hasContent() {
    if (el.noteInput.value.trim()) return true;
    if (el.locInput.value.trim()) return true;
    if (state.mode === "capture" && state.annotations.length > 0) return true;
    return false;
  }

  function cancelNow() {
    if (state.cancelled) return;
    state.cancelled = true;
    state.saving = true;
    if (state.inline) cancelInline();
    api.cancel();
  }

  /* ------------------------------------------------------------------ */
  /* 类型、提示                                                          */
  /* ------------------------------------------------------------------ */

  function setType(type, silent) {
    state.type = type === "idea" ? "idea" : "bug";
    el.card.dataset.type = state.type;
    var isBug = state.type === "bug";
    el.tabBug.setAttribute("aria-selected", String(isBug));
    el.tabIdea.setAttribute("aria-selected", String(!isBug));
    el.noteHint.textContent = isBug ? "不必写完整，先记下最关键的一句" : "灵感不必成熟，先抓住这一刻";
    el.noteInput.placeholder = isBug ? "哪里不对？怎么复现？" : "想到了什么？先记一句。";
    if (!silent && state.mode === "capture") {
      el.tabBug.blur();
      el.tabIdea.blur();
    }
  }

  function updateNoteMeta() {
    var len = el.noteInput.value.length;
    el.noteCount.textContent = len > 0 ? len + " 字" : "";
  }

  function autoGrowNote() {
    var isText = state.mode === "text";
    var minH = isText ? 132 : 92;
    var maxH = isText ? 214 : 164;
    el.noteInput.style.height = "auto";
    var h = Math.max(minH, Math.min(maxH, el.noteInput.scrollHeight + 2));
    el.noteInput.style.height = h + "px";
    if (!isText && state.mode === "capture") requestAnimationFrame(keepCardOnScreen);
  }

  function showFloat(message, duration) {
    el.floatMsg.textContent = message;
    el.floatMsg.hidden = false;
    // 重新触发轻微的弹出动画
    el.floatMsg.style.animation = "none";
    void el.floatMsg.offsetWidth;
    el.floatMsg.style.animation = "";
    if (floatTimer) clearTimeout(floatTimer);
    floatTimer = setTimeout(function () {
      el.floatMsg.hidden = true;
      floatTimer = null;
    }, duration || 1700);
  }

  function showError(message) {
    el.cardError.textContent = message;
    el.cardError.hidden = false;
    if (state.mode === "text") scheduleTextResize();
    else requestAnimationFrame(keepCardOnScreen);
  }

  function clearError() {
    if (!el.cardError.hidden) {
      el.cardError.hidden = true;
      el.cardError.textContent = "";
      if (state.mode === "text") scheduleTextResize();
    }
  }

  /* ------------------------------------------------------------------ */
  /* 框选                                                                */
  /* ------------------------------------------------------------------ */

  function pointFromEvent(e) {
    var rect = el.stage.getBoundingClientRect();
    var x = Math.min(Math.max(e.clientX - rect.left, 0), state.viewportW);
    var y = Math.min(Math.max(e.clientY - rect.top, 0), state.viewportH);
    return { x: x, y: y };
  }

  function insideSelection(p) {
    var s = state.selection;
    return !!s && p.x >= s.x && p.x <= s.x + s.w && p.y >= s.y && p.y <= s.y + s.h;
  }

  function onPointerDown(e) {
    if (state.mode !== "capture" || state.saving || !state.image) return;
    if (e.button !== 0) return;
    if (e.target && e.target.closest && e.target.closest("#card,#toolbar,#inlineText,.float-msg")) {
      return;
    }
    if (state.inline) {
      commitInline();
      return;
    }
    var p = pointFromEvent(e);
    state.escapeUntil = 0;
    if (state.activeTool && state.selection && insideSelection(p)) {
      e.preventDefault();
      el.noteInput.blur();
      el.locInput.blur();
      if (state.activeTool === "text") {
        openInlineText(p);
      } else {
        state.annDrag = {
          tool: state.activeTool,
          x0: p.x,
          y0: p.y,
          x1: p.x,
          y1: p.y,
          pointerId: e.pointerId,
        };
        capturePointer(e.pointerId);
      }
      return;
    }
    if (state.selection && insideSelection(p)) {
      e.preventDefault();
      el.noteInput.focus();
      return;
    }
    e.preventDefault();
    el.noteInput.blur();
    el.locInput.blur();
    state.selDrag = {
      x0: p.x,
      y0: p.y,
      x1: p.x,
      y1: p.y,
      pointerId: e.pointerId,
      started: false,
      backup: {
        selection: state.selection,
        annotations: state.annotations,
        history: state.history,
        tool: state.activeTool,
      },
    };
    capturePointer(e.pointerId);
  }

  function capturePointer(pointerId) {
    try {
      el.stage.setPointerCapture(pointerId);
    } catch (err) {
      /* 忽略：某些平台在窗口失焦时无法捕获 */
    }
  }

  function releasePointer(pointerId) {
    try {
      if (el.stage.hasPointerCapture(pointerId)) el.stage.releasePointerCapture(pointerId);
    } catch (err) {
      /* ignore */
    }
  }

  function onPointerMove(e) {
    if (state.mode !== "capture") return;
    if (state.selDrag) {
      var d = state.selDrag;
      if (d.pointerId !== e.pointerId) return;
      var p = pointFromEvent(e);
      d.x1 = p.x;
      d.y1 = p.y;
      if (!d.started) {
        if (Math.abs(d.x1 - d.x0) < 4 && Math.abs(d.y1 - d.y0) < 4) return;
        d.started = true;
        beginSelectionPreview();
      }
      var r = normalizeRect(d.x0, d.y0, d.x1, d.y1);
      state.selection = r;
      paintSelection();
      el.selectionSize.textContent = Math.round(r.w) + " × " + Math.round(r.h);
      return;
    }
    if (state.annDrag) {
      var a = state.annDrag;
      if (a.pointerId !== e.pointerId) return;
      var q = pointFromEvent(e);
      a.x1 = q.x;
      a.y1 = q.y;
      requestRender();
    }
  }

  function onPointerUp(e) {
    if (state.mode !== "capture") return;
    if (state.selDrag) {
      var d = state.selDrag;
      if (d.pointerId !== e.pointerId) return;
      state.selDrag = null;
      releasePointer(d.pointerId);
      if (!d.started) return;
      var p = pointFromEvent(e);
      var r = normalizeRect(d.x0, d.y0, p.x, p.y);
      r.x = Math.round(r.x);
      r.y = Math.round(r.y);
      r.w = Math.round(Math.min(state.viewportW - r.x, r.w));
      r.h = Math.round(Math.min(state.viewportH - r.y, r.h));
      if (r.w < 8 || r.h < 8) {
        restoreSelectionBackup(d.backup);
        return;
      }
      state.selection = r;
      paintSelection();
      state.activeTool = null;
      render();
      showEditorAfterSelection();
      return;
    }
    if (state.annDrag) {
      var a = state.annDrag;
      if (a.pointerId !== e.pointerId) return;
      state.annDrag = null;
      releasePointer(a.pointerId);
      var q = pointFromEvent(e);
      a.x1 = q.x;
      a.y1 = q.y;
      var ann = normalizedAnnotation(a);
      if (isValidAnnotation(ann)) {
        state.history.push(JSON.stringify(state.annotations));
        state.annotations.push(ann);
      }
      render();
      syncToolbar();
    }
  }

  function onPointerCancel(e) {
    if (state.selDrag && state.selDrag.pointerId === e.pointerId) {
      abortSelectionDrag();
    }
    if (state.annDrag && state.annDrag.pointerId === e.pointerId) {
      state.annDrag = null;
      render();
    }
  }

  function normalizeRect(x0, y0, x1, y1) {
    var x = Math.min(x0, x1);
    var y = Math.min(y0, y1);
    var w = Math.abs(x1 - x0);
    var h = Math.abs(y1 - y0);
    return { x: x, y: y, w: w, h: h };
  }

  function beginSelectionPreview() {
    state.activeTool = null;
    state.annotations = [];
    state.history = [];
    el.card.hidden = true;
    el.toolbar.hidden = true;
    el.bottomHint.hidden = true;
    el.idleHint.hidden = true;
    el.selection.hidden = false;
    syncToolbar();
    render();
  }

  function abortSelectionDrag() {
    if (!state.selDrag) return;
    var d = state.selDrag;
    state.selDrag = null;
    releasePointer(d.pointerId);
    if (!d.started) return;
    restoreSelectionBackup(d.backup);
  }

  function restoreSelectionBackup(backup) {
    state.selection = backup.selection;
    state.annotations = backup.annotations;
    state.history = backup.history;
    state.activeTool = backup.tool;
    paintSelection();
    render();
    syncToolbar();
    if (state.selection) {
      el.toolbar.hidden = false;
      el.bottomHint.hidden = false;
      el.idleHint.hidden = true;
      el.card.hidden = false;
    } else {
      el.toolbar.hidden = true;
      el.bottomHint.hidden = true;
      el.idleTitle.textContent = "拖动鼠标，框出要记下的画面";
      el.idleHint.hidden = false;
      el.card.hidden = true;
    }
  }

  function showEditorAfterSelection() {
    el.idleHint.hidden = true;
    el.toolbar.hidden = false;
    el.bottomHint.hidden = false;
    el.card.hidden = false;
    clearError();
    autoGrowNote();
    keepCardOnScreen();
    syncToolbar();
    state.escapeUntil = 0;
    setTimeout(function () {
      if (!state.saving && !state.inline) el.noteInput.focus();
    }, 40);
  }

  function paintSelection() {
    if (state.mode !== "capture" || !state.selection) {
      el.selection.hidden = true;
      return;
    }
    var s = state.selection;
    el.selection.hidden = false;
    el.selection.style.left = s.x + "px";
    el.selection.style.top = s.y + "px";
    el.selection.style.width = Math.max(0, s.w) + "px";
    el.selection.style.height = Math.max(0, s.h) + "px";
    el.toolbar.hidden = false;
    syncToolbar();
  }

  function startReselect() {
    if (state.inline) cancelInline();
    el.noteInput.blur();
    el.locInput.blur();
    state.activeTool = null;
    state.selection = null;
    state.annotations = [];
    state.history = [];
    state.escapeUntil = 0;
    paintSelection();
    render();
    syncToolbar();
    el.card.hidden = true;
    el.toolbar.hidden = true;
    el.bottomHint.hidden = true;
    el.idleTitle.textContent = "拖动鼠标，重新框选";
    el.idleHint.hidden = false;
  }

  function setTool(tool) {
    if (state.mode !== "capture") return;
    if (state.inline) commitInline();
    if (!state.selection) {
      showFloat("先拖动鼠标，框出要记的区域");
      return;
    }
    state.activeTool = state.activeTool === tool ? null : tool;
    syncToolbar();
  }

  function syncToolbar() {
    toolButtons.forEach(function (btn) {
      var on = btn.getAttribute("data-tool") === state.activeTool;
      btn.classList.toggle("active", on);
      btn.setAttribute("aria-pressed", String(on));
    });
    el.btnUndo.disabled = state.history.length === 0;
    el.selectionSize.textContent = state.selection
      ? Math.round(state.selection.w) + " × " + Math.round(state.selection.h)
      : "—";
  }

  function undo() {
    if (state.inline) return;
    if (!state.history.length) return;
    state.annotations = JSON.parse(state.history.pop());
    render();
    syncToolbar();
  }

  /* ------------------------------------------------------------------ */
  /* 标注：文字输入                                                      */
  /* ------------------------------------------------------------------ */

  function openInlineText(p) {
    var s = state.selection;
    if (!s) return;
    if (state.inline) commitInline();
    var width = 180;
    var x = Math.min(Math.max(p.x + 2, s.x + 4), s.x + s.w - width - 4);
    var y = Math.min(Math.max(p.y - 12, s.y + 4), s.y + s.h - 38);
    if (x < s.x + 4) x = s.x + 4;
    if (y < s.y + 4) y = s.y + 4;
    state.inline = { x: x, y: y };
    el.inlineText.value = "";
    el.inlineText.style.left = x + "px";
    el.inlineText.style.top = y + "px";
    el.inlineText.hidden = false;
    el.inlineText.focus();
  }

  function commitInline() {
    if (!state.inline) return;
    var info = state.inline;
    var text = el.inlineText.value.trim();
    state.inline = null;
    el.inlineText.hidden = true;
    el.inlineText.value = "";
    el.inlineText.blur();
    if (text && state.selection) {
      state.history.push(JSON.stringify(state.annotations));
      state.annotations.push({ type: "text", x: info.x, y: info.y, text: text });
      render();
      syncToolbar();
    }
  }

  function cancelInline() {
    if (!state.inline) return;
    state.inline = null;
    el.inlineText.hidden = true;
    el.inlineText.value = "";
    el.inlineText.blur();
  }

  /* ------------------------------------------------------------------ */
  /* 标注：规范化与绘制                                                  */
  /* ------------------------------------------------------------------ */

  function normalizedAnnotation(drag) {
    if (!drag) return null;
    if (drag.tool === "arrow") {
      return { type: "arrow", x1: drag.x0, y1: drag.y0, x2: drag.x1, y2: drag.y1 };
    }
    var r = normalizeRect(drag.x0, drag.y0, drag.x1, drag.y1);
    return { type: drag.tool, x: r.x, y: r.y, w: r.w, h: r.h };
  }

  function isValidAnnotation(a) {
    if (!a) return false;
    if (a.type === "arrow") {
      return Math.hypot(a.x2 - a.x1, a.y2 - a.y1) >= 5;
    }
    return a.w >= 5 && a.h >= 5;
  }

  function roundRectPath(c, x, y, w, h, r) {
    r = Math.max(0, Math.min(r, w / 2, h / 2));
    c.beginPath();
    c.moveTo(x + r, y);
    c.arcTo(x + w, y, x + w, y + h, r);
    c.arcTo(x + w, y + h, x, y + h, r);
    c.arcTo(x, y + h, x, y, r);
    c.arcTo(x, y, x + w, y, r);
    c.closePath();
  }

  function drawArrow(c, a) {
    var dx = a.x2 - a.x1;
    var dy = a.y2 - a.y1;
    var len = Math.hypot(dx, dy);
    if (len < 1) return;
    var ux = dx / len;
    var uy = dy / len;
    var px = -uy;
    var py = ux;
    var head = Math.min(18, Math.max(11, len * 0.24));
    var bx = a.x2 - ux * head;
    var by = a.y2 - uy * head;
    var wing = head * 0.5;
    var wx1 = bx + px * wing;
    var wy1 = by + py * wing;
    var wx2 = bx - px * wing;
    var wy2 = by - py * wing;

    function paint(color, lineWidth) {
      c.save();
      c.strokeStyle = color;
      c.fillStyle = color;
      c.lineWidth = lineWidth;
      c.lineCap = "round";
      c.lineJoin = "round";
      c.beginPath();
      c.moveTo(a.x1, a.y1);
      c.lineTo(bx, by);
      c.stroke();
      c.beginPath();
      c.moveTo(a.x2 + ux * 1.2, a.y2 + uy * 1.2);
      c.lineTo(wx1, wy1);
      c.lineTo(wx2, wy2);
      c.closePath();
      c.fill();
      c.stroke();
      c.restore();
    }
    paint(COLORS.arrowHalo, 5.6);
    paint(COLORS.arrow, 2.9);
  }

  function drawRect(c, a) {
    var halo = function () {
      roundRectPath(c, a.x, a.y, a.w, a.h, 2.5);
      c.stroke();
    };
    c.save();
    c.lineJoin = "round";
    c.strokeStyle = COLORS.rectHalo;
    c.lineWidth = 5.2;
    halo();
    c.strokeStyle = COLORS.arrow;
    c.lineWidth = 2.6;
    halo();
    c.restore();
  }

  function drawHighlight(c, a) {
    c.save();
    roundRectPath(c, a.x, a.y, a.w, a.h, 2);
    c.fillStyle = COLORS.highlight;
    c.fill();
    c.restore();
  }

  function drawMosaic(c, a, image, viewW, viewH) {
    if (!image) return;
    var w = Math.max(1, a.w);
    var h = Math.max(1, a.h);
    var block = 12;
    var sw = Math.max(1, Math.round(w / block));
    var sh = Math.max(1, Math.round(h / block));
    var tmp = document.createElement("canvas");
    tmp.width = sw;
    tmp.height = sh;
    var tc = tmp.getContext("2d");
    var sx = a.x * (image.naturalWidth / viewW);
    var sy = a.y * (image.naturalHeight / viewH);
    var sWidth = w * (image.naturalWidth / viewW);
    var sHeight = h * (image.naturalHeight / viewH);
    tc.imageSmoothingEnabled = true;
    tc.drawImage(image, sx, sy, sWidth, sHeight, 0, 0, sw, sh);
    c.save();
    c.imageSmoothingEnabled = false;
    c.drawImage(tmp, 0, 0, sw, sh, a.x, a.y, w, h);
    c.restore();
  }

  function drawTextAnnotation(c, a) {
    var text = String(a.text || "").trim();
    if (!text) return;
    c.save();
    c.font = '600 18px -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif';
    c.textBaseline = "alphabetic";
    var tw = c.measureText(text).width;
    var w = Math.max(34, tw + 20);
    var h = 32;
    roundRectPath(c, a.x, a.y, w, h, 7);
    c.fillStyle = COLORS.textBg;
    c.fill();
    c.strokeStyle = "rgba(160, 110, 40, .35)";
    c.lineWidth = 1;
    c.stroke();
    c.fillStyle = COLORS.textInk;
    c.fillText(text, a.x + 10, a.y + 22.5);
    c.restore();
  }

  function drawAnnotation(c, a, image, viewW, viewH) {
    if (!a) return;
    switch (a.type) {
      case "arrow":
        drawArrow(c, a);
        break;
      case "rect":
        drawRect(c, a);
        break;
      case "highlight":
        drawHighlight(c, a);
        break;
      case "mosaic":
        drawMosaic(c, a, image, viewW, viewH);
        break;
      case "text":
        drawTextAnnotation(c, a);
        break;
      default:
        break;
    }
  }

  function render() {
    if (!ctx || !state.image) return;
    var c = ctx;
    c.save();
    c.setTransform(1, 0, 0, 1, 0, 0);
    c.clearRect(0, 0, el.canvas.width, el.canvas.height);
    var kx = state.image.naturalWidth / state.viewportW;
    var ky = state.image.naturalHeight / state.viewportH;
    c.setTransform(kx, 0, 0, ky, 0, 0);
    for (var i = 0; i < state.annotations.length; i++) {
      drawAnnotation(c, state.annotations[i], state.image, state.viewportW, state.viewportH);
    }
    if (state.annDrag) {
      var draft = normalizedAnnotation(state.annDrag);
      if (draft && isValidAnnotation(draft)) {
        drawAnnotation(c, draft, state.image, state.viewportW, state.viewportH);
      }
    }
    c.restore();
  }

  function requestRender() {
    if (renderQueued) return;
    renderQueued = true;
    requestAnimationFrame(function () {
      renderQueued = false;
      render();
    });
  }

  function exportSelectionPng() {
    var s = state.selection;
    if (!s || !state.image) throw new Error("还没有框选区域");
    var kx = state.image.naturalWidth / state.viewportW;
    var ky = state.image.naturalHeight / state.viewportH;
    var outW = Math.max(1, Math.round(s.w * kx));
    var outH = Math.max(1, Math.round(s.h * ky));
    var tmp = document.createElement("canvas");
    tmp.width = outW;
    tmp.height = outH;
    var c = tmp.getContext("2d");
    c.imageSmoothingEnabled = true;
    c.drawImage(
      state.image,
      s.x * kx,
      s.y * ky,
      s.w * kx,
      s.h * ky,
      0,
      0,
      outW,
      outH
    );
    c.setTransform(kx, 0, 0, ky, -s.x * kx, -s.y * ky);
    for (var i = 0; i < state.annotations.length; i++) {
      drawAnnotation(c, state.annotations[i], state.image, state.viewportW, state.viewportH);
    }
    return tmp.toDataURL("image/png");
  }

  /* ------------------------------------------------------------------ */
  /* 保存                                                                */
  /* ------------------------------------------------------------------ */

  function restoreSaveButton() {
    if (!el.btnSave) return;
    el.btnSave.disabled = false;
    el.saveLabel.textContent = "保存";
  }

  function saveFailed(message) {
    state.saving = false;
    restoreSaveButton();
    showError(message || "保存失败，请再试一次");
    if (state.mode === "text") scheduleTextResize();
  }

  async function saveCurrent() {
    if (state.saving || state.cancelled || !state.initialized) return;
    if (state.mode === "capture") {
      if (!state.selection) {
        showFloat("先拖动鼠标，框出要记的区域");
        return;
      }
    }
    if (state.inline) commitInline();
    var note = el.noteInput.value;
    var location = el.locInput.value;
    var trimmed = note.trim();
    if (state.mode === "text" && !trimmed) {
      showError(state.type === "idea" ? "写一句灵感再保存" : "写一句问题描述再保存");
      el.noteInput.focus();
      return;
    }
    if (state.mode === "capture" && state.type === "idea" && !trimmed) {
      showError("灵感至少写一句话，再保存");
      el.noteInput.focus();
      return;
    }
    clearError();
    state.saving = true;
    el.btnSave.disabled = true;
    el.saveLabel.textContent = "正在写入…";
    var payload = {
      type: state.type,
      note: note,
      location: location,
      imageDataUrl: undefined,
    };
    try {
      if (state.mode === "capture") payload.imageDataUrl = exportSelectionPng();
    } catch (err) {
      saveFailed("生成截图失败：" + (err && err.message ? err.message : "未知错误"));
      return;
    }
    try {
      var result = await api.save(payload);
      if (!result || !result.ok) {
        saveFailed(result && result.error ? result.error : "保存失败，请再试一次");
        return;
      }
      if (result.duplicate) {
        saveFailed("刚才这一条已经保存过了，请重新记录。");
      }
      // 成功后主进程会关闭本窗口，这里无需恢复状态
    } catch (err) {
      saveFailed((err && err.message) || "保存遇到问题，请再试一次");
    }
  }

  /* ------------------------------------------------------------------ */
  /* 纯文字小窗：随内容调整窗口高度                                      */
  /* ------------------------------------------------------------------ */

  function scheduleTextResize() {
    if (resizeQueued) return;
    resizeQueued = true;
    requestAnimationFrame(function () {
      resizeQueued = false;
      resizeTextNow();
    });
  }

  function resizeTextNow() {
    if (state.mode !== "text") return;
    var rect = el.card.getBoundingClientRect();
    if (!rect.height) return;
    var height = Math.min(680, Math.max(360, Math.ceil(rect.bottom + 34)));
    if (api.resizeWindow) api.resizeWindow(height);
  }
})();
