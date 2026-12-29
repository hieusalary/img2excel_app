function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  var recipient = data.to || Session.getActiveUser().getEmail();
  var attachments = (data.attachments || []).map(function(att) {
    var bytes = Utilities.base64Decode(att.base64);
    return Utilities.newBlob(bytes, att.mime || "image/png", att.filename || "screenshot.png");
  });

  GmailApp.sendEmail(recipient, data.subject, "Vui long xem email dang HTML.", {
    htmlBody: data.html_body,
    attachments: attachments
  });

  return ContentService
    .createTextOutput(JSON.stringify({ status: "ok" }))
    .setMimeType(ContentService.MimeType.JSON);
}
