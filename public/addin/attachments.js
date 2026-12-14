// Sorts the attachments of the open email into what the pane does with each one.
// Pure function. No Office.js, no DOM. It is tested in Node (test/addin.test.js).
//
// Input: item.attachments from Outlook (AttachmentDetails: { id, name, size, attachmentType, isInline }).
// Rules:
//  - inline images (signature logos) are ignored
//  - cloud links ("Upload and share") have no file content: they cannot be read
//  - attached Outlook items (an email inside the email) are not read
//  - PDFs are found by the .pdf file extension (Outlook's contentType is deprecated)
//  - a PDF over the size limit is skipped before it is downloaded
//  - only the first maxPdfs PDFs are sent
//  - other files (xlsx, docx, images) are listed by name only
(function (root) {
  "use strict";

  var PDF = /\.pdf$/i;

  function classifyAttachments(list, opts) {
    var maxPdfs = (opts && opts.maxPdfs) || 3;
    var maxBytes = ((opts && opts.maxPdfMb) || 25) * 1024 * 1024;
    var out = { pdfs: [], extraPdfs: [], largePdfs: [], cloud: [], items: [], others: [], inlineCount: 0 };

    (list || []).forEach(function (a) {
      var type = String(a.attachmentType || "").toLowerCase();
      if (a.isInline) { out.inlineCount++; return; }
      if (type === "cloud") { out.cloud.push(a); return; }
      if (type === "item") { out.items.push(a); return; }
      if (!PDF.test(a.name || "")) { out.others.push(a); return; }
      if (typeof a.size === "number" && a.size > maxBytes) { out.largePdfs.push(a); return; }
      (out.pdfs.length < maxPdfs ? out.pdfs : out.extraPdfs).push(a);
    });
    return out;
  }

  root.OmdAttachments = { classifyAttachments: classifyAttachments };
})(typeof window !== "undefined" ? window : globalThis);
