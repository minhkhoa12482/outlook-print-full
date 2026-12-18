/* In Full Trang - cửa sổ xem trước khi in */
(function () {
  "use strict";

  var STORAGE_KEY = "printFullPayload";
  var SETTINGS_KEY = "printFullSettings";
  var PAPERS = { A4: [210, 297], A3: [297, 420], Letter: [215.9, 279.4] }; // mm
  var PX_PER_MM = 96 / 25.4;

  var payload = null;
  var chunks = [];
  var received = 0;

  function $(id) { return document.getElementById(id); }

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }

  /* ---------- Cài đặt ---------- */
  function loadSettings() {
    try {
      var s = JSON.parse(localStorage.getItem(SETTINGS_KEY) || "{}");
      ["paper", "orient", "margin", "scale"].forEach(function (k) {
        if (s[k] && $("pf-" + k).querySelector('option[value="' + s[k] + '"]')) $("pf-" + k).value = s[k];
      });
      if (typeof s.wrap === "boolean") $("pf-wrap").checked = s.wrap;
      if (typeof s.avoid === "boolean") $("pf-avoid").checked = s.avoid;
    } catch (e) { /* bỏ qua */ }
  }

  function saveSettings() {
    try {
      localStorage.setItem(SETTINGS_KEY, JSON.stringify({
        paper: $("pf-paper").value, orient: $("pf-orient").value, margin: $("pf-margin").value,
        scale: $("pf-scale").value, wrap: $("pf-wrap").checked, avoid: $("pf-avoid").checked
      }));
    } catch (e) { /* bỏ qua */ }
  }

  /* ---------- Hiển thị email ---------- */
  // Đổi các bộ chọn html/body trong CSS của email sang #pf-mail để không ảnh hưởng thanh công cụ
  function scopeCss(css) {
    return css.replace(/(^|[},;\s])(html|body)(?=[\s{,.:#\[>~+])/gi, function (m, pre) {
      return pre + "#pf-mail";
    });
  }

  function renderHeader(meta) {
    var h = $("pf-header");
    if (!payload.showHeader || !meta) { h.hidden = true; return; }
    var rows = (meta.rows || []).map(function (r) {
      return '<tr><td class="k">' + esc(r[0]) + ':</td><td class="v">' + esc(r[1]) + "</td></tr>";
    }).join("");
    h.innerHTML = '<div class="pf-subject">' + esc(meta.subject) + "</div><table>" + rows + "</table>";
    h.hidden = false;
  }

  function renderMail(html) {
    var doc = new DOMParser().parseFromString(html || "", "text/html");
    doc.querySelectorAll("script, iframe, object, embed, base, meta, link").forEach(function (el) { el.remove(); });
    // Bỏ thuộc tính sự kiện (onclick, onload...)
    doc.querySelectorAll("*").forEach(function (el) {
      Array.prototype.slice.call(el.attributes).forEach(function (a) {
        if (/^on/i.test(a.name)) el.removeAttribute(a.name);
      });
    });

    var css = Array.prototype.map.call(doc.querySelectorAll("style"), function (s) {
      var t = s.textContent; s.remove(); return t;
    }).join("\n");

    var mail = $("pf-mail");
    mail.innerHTML = "<style>" + scopeCss(css) + "</style>" + (doc.body ? doc.body.innerHTML : "");

    // Giữ màu nền / style của thẻ body trong email
    if (doc.body) {
      var bodyStyle = doc.body.getAttribute("style");
      if (bodyStyle) mail.setAttribute("style", bodyStyle);
      var bg = doc.body.getAttribute("bgcolor");
      if (bg) mail.style.backgroundColor = bg;
    }

    // Tránh các khối có chiều cao cố định / overflow ẩn làm mất nội dung khi in
    mail.querySelectorAll("[style]").forEach(function (el) {
      var s = el.style;
      if (s.overflow === "hidden" || s.overflowX === "hidden" || s.overflowY === "hidden") {
        s.overflow = "visible";
      }
      if (s.maxHeight) s.maxHeight = "none";
      if (s.position === "fixed") s.position = "static";
    });

    // Bố cục lại khi ảnh tải xong (ảnh làm thay đổi độ rộng)
    mail.querySelectorAll("img").forEach(function (img) {
      if (!img.complete) img.addEventListener("load", layout);
      img.addEventListener("error", layout);
    });
  }

  /* ---------- Khổ giấy & thu nhỏ ---------- */
  function layout() {
    var paper = PAPERS[$("pf-paper").value] || PAPERS.A4;
    var landscape = $("pf-orient").value === "landscape";
    var margin = parseFloat($("pf-margin").value) || 10;
    var wMm = landscape ? paper[1] : paper[0];
    var printableMm = wMm - 2 * margin;
    var printablePx = Math.floor(printableMm * PX_PER_MM);

    $("pageStyle").textContent = "@page { size: " + $("pf-paper").value + " " +
      (landscape ? "landscape" : "portrait") + "; margin: " + margin + "mm; }";

    var sheet = $("pf-sheet");
    var mail = $("pf-mail");
    sheet.style.width = printablePx + "px";
    sheet.style.padding = Math.round(margin * PX_PER_MM) + "px";
    sheet.classList.toggle("pf-wrap-words", $("pf-wrap").checked);
    sheet.classList.toggle("pf-avoid-break", $("pf-avoid").checked);

    // Đo độ rộng thật của nội dung ở tỉ lệ 100%
    mail.style.zoom = "1";
    mail.style.width = printablePx + "px";
    var natural = Math.max(mail.scrollWidth, printablePx);
    mail.querySelectorAll("table, img, div, pre").forEach(function (el) {
      var r = el.getBoundingClientRect();
      var left = r.left - mail.getBoundingClientRect().left;
      if (left + r.width > natural) natural = Math.ceil(left + r.width);
    });

    var scale;
    var mode = $("pf-scale").value;
    if (mode === "fit") scale = Math.min(1, printablePx / natural);
    else scale = parseInt(mode, 10) / 100;

    // Đặt độ rộng sao cho sau khi zoom vừa đúng vùng in
    mail.style.width = Math.floor(printablePx / scale) + "px";
    mail.style.zoom = String(scale);

    var overflow = mode !== "fit" && natural * scale > printablePx + 1;
    $("pf-info").textContent = "Vùng in rộng " + printableMm.toFixed(0) + " mm · nội dung " +
      Math.round(scale * 100) + "%" + (overflow ? " · ⚠ vẫn rộng hơn khổ giấy, nên chọn \"Tự vừa khổ giấy\"" : "");
    saveSettings();
  }

  function show(p) {
    payload = p;
    if (p.meta && p.meta.subject) document.title = "In - " + p.meta.subject;
    renderHeader(p.meta);
    renderMail(p.html);
    layout();
    // Bố cục lại sau khi font/ảnh ổn định
    setTimeout(layout, 300);
    setTimeout(layout, 1500);
  }

  /* ---------- Nhận dữ liệu từ taskpane ---------- */
  function fromStorage() {
    try {
      var t = localStorage.getItem(STORAGE_KEY);
      if (t) { localStorage.removeItem(STORAGE_KEY); return JSON.parse(t); }
    } catch (e) { /* bỏ qua */ }
    return null;
  }

  function onParentMessage(arg) {
    var msg;
    try { msg = JSON.parse(arg.message); } catch (e) { return; }
    if (msg.type !== "chunk" || payload) return;
    if (!chunks.length) chunks = new Array(msg.total);
    if (chunks[msg.index] == null) { chunks[msg.index] = msg.data; received++; }
    if (received === msg.total) {
      try { show(JSON.parse(chunks.join(""))); }
      catch (e) { $("pf-mail").innerHTML = '<div id="pf-loading">Lỗi đọc dữ liệu email.</div>'; }
    }
  }

  function requestFromParent() {
    var ui = Office.context && Office.context.ui;
    if (!ui || !Office.context.requirements.isSetSupported("DialogApi", "1.2")) {
      $("pf-mail").innerHTML = '<div id="pf-loading">Không nhận được nội dung email. Hãy đóng cửa sổ này và bấm lại "Mở bản xem in".</div>';
      return;
    }
    ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, onParentMessage, function () {
      ui.messageParent(JSON.stringify({ type: "ready" }));
    });
  }

  /* ---------- Tải file HTML ---------- */
  function download() {
    var html = "<!DOCTYPE html><html><head><meta charset='UTF-8'><title>" + esc(document.title) + "</title>" +
      "<style>" + $("pageStyle").textContent + " body{margin:0;font-family:Segoe UI,Arial,sans-serif}</style></head><body>" +
      $("pf-sheet").outerHTML.replace(/box-shadow[^;"]*;?/g, "") + "</body></html>";
    var blob = new Blob([html], { type: "text/html;charset=utf-8" });
    var a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = ((payload && payload.meta && payload.meta.subject) || "email")
      .replace(/[^\p{L}\p{N} ._-]/gu, "").trim().slice(0, 80) + ".html";
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  }

  /* ---------- Khởi động ---------- */
  function init() {
    loadSettings();
    ["pf-paper", "pf-orient", "pf-margin", "pf-scale", "pf-wrap", "pf-avoid"].forEach(function (id) {
      $(id).addEventListener("change", function () { if (payload) layout(); });
    });
    $("pf-print").addEventListener("click", function () { layout(); window.print(); });
    $("pf-download").addEventListener("click", download);
    window.addEventListener("beforeprint", function () { if (payload) layout(); });

    // Chế độ thử ngoài Outlook: print.html?demo=1
    if (/[?&]demo=1/.test(location.search) && window.PF_DEMO) { show(window.PF_DEMO); return; }

    var p = fromStorage();
    if (p) { show(p); }
    if (window.Office && Office.onReady) {
      Office.onReady(function () { if (!payload) requestFromParent(); });
    }
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();
