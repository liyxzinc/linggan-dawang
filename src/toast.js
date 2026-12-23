/* global window, document */
(function () {
  "use strict";

  var api = window.lingganToast;
  if (!api) return;

  var toast = document.getElementById("toast");
  var icon = document.getElementById("toastIcon");
  var text = document.getElementById("toastText");
  var action = document.getElementById("toastAction");
  var actionLabel = document.getElementById("toastActionLabel");

  var ICONS = {
    success:
      '<svg viewBox="0 0 20 20"><circle cx="10" cy="10" r="7.5"/><path d="m6.6 10.2 2.2 2.2 4.6-4.8"/></svg>',
    error:
      '<svg viewBox="0 0 20 20"><path d="M10 3.2 17 15.8H3L10 3.2Z"/><path d="M10 8v3.6"/><path d="M10 13.4h.01"/></svg>',
    pending:
      '<svg viewBox="0 0 20 20"><circle cx="10" cy="10" r="7.5"/><path d="M10 6.2V10l2.6 1.7"/></svg>',
  };

  var hideTimer = null;

  api.onShow(function (payload) {
    if (!payload) return;
    var tone = payload.tone === "error" || payload.tone === "pending" ? payload.tone : "success";
    toast.dataset.tone = tone;
    icon.innerHTML = ICONS[tone] || ICONS.success;
    text.textContent = payload.text || "";

    var clickable = !!payload.clickable;
    toast.classList.toggle("clickable", clickable);
    action.hidden = !clickable;
    if (clickable) {
      actionLabel.textContent =
        payload.action === "open-doc" ? "打开文档" : payload.action === "open-settings" ? "去处理" : "查看";
    }
    toast.setAttribute("role", clickable ? "button" : "status");
    toast.setAttribute("aria-label", clickable ? (payload.text || "") + "，点击" + actionLabel.textContent : payload.text || "");

    // 重新触发入场动画
    toast.classList.remove("show");
    void toast.offsetWidth;
    toast.classList.add("show");

    if (hideTimer) clearTimeout(hideTimer);
    hideTimer = null;
  });

  toast.addEventListener("click", function () {
    api.onClick();
    toast.classList.remove("show");
  });
})();
