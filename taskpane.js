/* In Full Trang - taskpane: lấy nội dung email rồi mở cửa sổ xem trước khi in */
(function () {
  "use strict";

  var STORAGE_KEY = "printFullPayload";
  var CHUNK_SIZE = 200000; // ký tự mỗi lần gửi qua messageChild
  var dialog = null;
  var payloadText = "";

  function $(id) { return document.getElementById(id); }

  function setStatus(msg, isErr) {
    var el = $("status");
    el.textContent = msg || "";
    el.className = isErr ? "err" : "";
  }

  function call(fn) {
    // Bọc API dạng callback của Office.js thành Promise
    return new Promise(function (resolve, reject) {
      fn(function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded) resolve(res.value);
        else reject(res.error || new Error("Lỗi không xác định"));
      });
    });
  }

  function fmtPerson(p) {
    if (!p) return "";
    if (p.displayName && p.emailAddress && p.displayName !== p.emailAddress) {
      return p.displayName + " <" + p.emailAddress + ">";
    }
    return p.displayName || p.emailAddress || "";
  }

  function fmtList(list) {
    if (!list || !list.length) return "";
    return list.map(fmtPerson).join("; ");
  }

  function fmtDate(d) {
    if (!d) return "";
    try {
      return new Date(d).toLocaleString("vi-VN", {
        weekday: "long", year: "numeric", month: "2-digit", day: "2-digit",
        hour: "2-digit", minute: "2-digit"
      });
    } catch (e) { return String(d); }
  }

  function getMeta(item) {
    var isAppt = item.itemType === Office.MailboxEnums.ItemType.Appointment;
    var meta = { subject: item.subject || "(Không có tiêu đề)", rows: [] };
    if (isAppt) {
      meta.rows.push(["Người tổ chức", fmtPerson(item.organizer)]);
      meta.rows.push(["Bắt đầu", fmtDate(item.start)]);
      meta.rows.push(["Kết thúc", fmtDate(item.end)]);
      meta.rows.push(["Địa điểm", item.location || ""]);
      meta.rows.push(["Bắt buộc", fmtList(item.requiredAttendees)]);
      meta.rows.push(["Tùy chọn", fmtList(item.optionalAttendees)]);
    } else {
      meta.rows.push(["Từ", fmtPerson(item.from)]);
      meta.rows.push(["Ngày gửi", fmtDate(item.dateTimeCreated)]);
      meta.rows.push(["Đến", fmtList(item.to)]);
      meta.rows.push(["Cc", fmtList(item.cc)]);
    }
    var files = (item.attachments || []).filter(function (a) { return !a.isInline; });
    if (files.length) {
      meta.rows.push(["Đính kèm", files.map(function (a) { return a.name; }).join("; ")]);
    }
    meta.rows = meta.rows.filter(function (r) { return r[1]; });
    return meta;
  }

  // Thay ảnh "cid:" bằng dữ liệu base64 của ảnh nhúng (cần Mailbox 1.8)
  function embedInlineImages(item, html) {
    var inline = (item.attachments || []).filter(function (a) { return a.isInline; });
    if (!inline.length || html.indexOf("cid:") === -1) return Promise.resolve(html);
    if (!Office.context.requirements.isSetSupported("Mailbox", "1.8") || !item.getAttachmentContentAsync) {
      return Promise.resolve(html);
    }

    var doc = new DOMParser().parseFromString(html, "text/html");
    var imgs = Array.prototype.slice.call(doc.querySelectorAll('img[src^="cid:"], img[src^="CID:"]'));
    if (!imgs.length) return Promise.resolve(html);

    // Ghép cid với file đính kèm: ưu tiên trùng tên, còn lại theo thứ tự
    var used = {};
    var plan = imgs.map(function (img) {
      var cid = decodeURIComponent(img.getAttribute("src").slice(4));
      var base = cid.split("@")[0].toLowerCase();
      var att = inline.find(function (a) { return !used[a.id] && a.name && a.name.toLowerCase() === base; });
      if (att) used[att.id] = true;
      return { img: img, att: att };
    });
    plan.forEach(function (p) {
      if (!p.att) {
        var next = inline.find(function (a) { return !used[a.id]; });
        if (next) { used[next.id] = true; p.att = next; }
      }
    });

    var cache = {};
    function load(att) {
      if (!cache[att.id]) {
        cache[att.id] = call(function (cb) { item.getAttachmentContentAsync(att.id, cb); })
          .then(function (c) {
            if (c.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) return null;
            var type = att.contentType || "image/png";
            return "data:" + type + ";base64," + c.content;
          })
          .catch(function () { return null; });
      }
      return cache[att.id];
    }

    return Promise.all(plan.map(function (p) {
      if (!p.att) return null;
      return load(p.att).then(function (url) { if (url) p.img.setAttribute("src", url); });
    })).then(function () {
      return "<!DOCTYPE html>" + doc.documentElement.outerHTML;
    });
  }

  function sendChunks() {
    if (!dialog || !dialog.messageChild) return;
    var total = Math.max(1, Math.ceil(payloadText.length / CHUNK_SIZE));
    for (var i = 0; i < total; i++) {
      dialog.messageChild(JSON.stringify({
        type: "chunk", index: i, total: total,
        data: payloadText.substr(i * CHUNK_SIZE, CHUNK_SIZE)
      }));
    }
  }

  function onDialogMessage(arg) {
    var msg;
    try { msg = JSON.parse(arg.message); } catch (e) { return; }
    if (msg.type === "ready") sendChunks();
    else if (msg.type === "close") { try { dialog.close(); } catch (e) { /* bỏ qua */ } dialog = null; }
  }

  function onDialogEvent() {
    // Người dùng đóng cửa sổ
    dialog = null;
    setStatus("Đã đóng bản xem in.");
  }

  function openDialog(inIframe) {
    var url = new URL("print.html", window.location.href).href;
    Office.context.ui.displayDialogAsync(url, { height: 90, width: 85, displayInIframe: !!inIframe }, function (res) {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        // 12009/12011: cửa sổ bị chặn -> thử mở dạng khung trong trang
        if (!inIframe && (res.error.code === 12009 || res.error.code === 12011)) return openDialog(true);
        setStatus("Không mở được cửa sổ: " + res.error.message, true);
        $("btnOpen").disabled = false;
        return;
      }
      dialog = res.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, onDialogMessage);
      dialog.addEventHandler(Office.EventType.DialogEventReceived, onDialogEvent);
      setStatus("Đã mở bản xem in. Chọn khổ giấy rồi bấm In.");
      $("btnOpen").disabled = false;
    });
  }

  function run() {
    var item = Office.context.mailbox.item;
    if (!item) { setStatus("Hãy chọn một email.", true); return; }

    $("btnOpen").disabled = true;
    setStatus("Đang lấy nội dung email...");

    call(function (cb) { item.body.getAsync(Office.CoercionType.Html, cb); })
      .then(function (html) {
        if ($("optImages").checked) {
          setStatus("Đang tải ảnh nhúng...");
          return embedInlineImages(item, html);
        }
        return html;
      })
      .then(function (html) {
        var payload = {
          html: html,
          meta: getMeta(item),
          showHeader: $("optHeader").checked
        };
        payloadText = JSON.stringify(payload);

        // Cách 1: localStorage (cùng domain). Cách 2: gửi qua messageChild khi cửa sổ báo "ready".
        try {
          localStorage.setItem(STORAGE_KEY, payloadText);
        } catch (e) {
          try { localStorage.removeItem(STORAGE_KEY); } catch (e2) { /* bỏ qua */ }
        }

        if (dialog) { try { dialog.close(); } catch (e) { /* bỏ qua */ } dialog = null; }
        openDialog(false);
      })
      .catch(function (err) {
        setStatus("Lỗi: " + (err && err.message ? err.message : err), true);
        $("btnOpen").disabled = false;
      });
  }

  Office.onReady(function (info) {
    if (info.host !== Office.HostType.Outlook) {
      setStatus("Add-in này chỉ chạy trong Outlook.", true);
      return;
    }
    $("btnOpen").disabled = false;
    $("btnOpen").addEventListener("click", run);
    setStatus("");

    // Khi chuyển sang email khác trong lúc khung đang ghim
    if (Office.context.mailbox.addHandlerAsync && Office.EventType.ItemChanged) {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () {
        setStatus("");
      });
    }
  });
})();
