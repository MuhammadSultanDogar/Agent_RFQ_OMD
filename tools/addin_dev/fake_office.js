// FAKE Office.js for a browser test. It imitates the parts of Outlook the pane uses. It is not Outlook.
(function () {
  var handler = null, current = null, delay = 20;
  var b64 = btoa("%PDF-1.4\nfake pdf bytes");
  function mk(o) {
    return {
      itemType: "message", itemId: o.id, subject: o.subject, from: o.fromEmail ? { displayName: o.fromName, emailAddress: o.fromEmail } : null,
      dateTimeCreated: new Date("2026-12-14T08:00:00Z"), attachments: o.attachments || [],
      body: { getAsync: function (t, cb) { setTimeout(function () { cb({ status: "succeeded", value: o.body }); }, delay); } },
      getAttachmentContentAsync: function (id, cb) {
        setTimeout(function () {
          if (id === "gone") cb({ status: "failed", error: { code: "InvalidAttachmentId", message: "x" } });
          else if (id === "linkformat") cb({ status: "succeeded", value: { format: "url", content: "https://x" } });
          else cb({ status: "succeeded", value: { format: "base64", content: b64 } });
        }, delay);
      },
    };
  }
  var att = function (id, name, extra) { return Object.assign({ id: id, name: name, size: 2000, attachmentType: "file", isInline: false }, extra || {}); };
  window.Office = {
    HostType: { Outlook: "Outlook" }, MailboxEnums: { ItemType: { Message: "message" } }, CoercionType: { Text: "text" },
    AsyncResultStatus: { Succeeded: "succeeded" }, EventType: { ItemChanged: "olkItemSelectedChanged" },
    onReady: function () {}, // the test calls OmdPane.init itself
    context: {
      requirements: { isSetSupported: function () { return window.__fake.supported; } },
      mailbox: { get item() { return current; }, addHandlerAsync: function (t, h, cb) { handler = h; cb({ status: "succeeded" }); } },
    },
  };
  window.__fake = {
    supported: true,
    mk: mk, att: att,
    select: function (o) { current = o ? mk(o) : null; if (handler) handler({ type: "olkItemSelectedChanged" }); },
    selectSilently: function (o) { current = o ? mk(o) : null; }, // the event does NOT fire
    handlerRegistered: function () { return !!handler; },
  };
})();
