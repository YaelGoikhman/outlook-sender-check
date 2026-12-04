/*
 * Support Sender Check - Outlook Smart Alerts add-in
 * Before every send: if the mail is NOT sent from the support address,
 * and it goes to an external recipient OR is part of a thread that went
 * to support - block it and show a prompt ("Send anyway" / "Don't send").
 */

// ===================== SETTINGS =====================
var SUPPORT_ADDRESS = "support@cadysolutions.com";
// Text that identifies a support thread inside the quoted body of a reply.
// Add the support mailbox display name here too (e.g. "CADY Support").
var SUPPORT_MARKERS = ["support@cadysolutions.com"];
// Organization domains - anyone outside these is a customer.
var INTERNAL_DOMAINS = ["cadysolutions.com"];
// ====================================================

function getAsyncP(fn) {
  return new Promise(function (resolve, reject) {
    fn(function (r) {
      if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
      else reject(r.error);
    });
  });
}

function domainOf(addr) {
  var i = addr.lastIndexOf("@");
  return i >= 0 ? addr.substring(i + 1) : "";
}

function onMessageSendHandler(event) {
  var item = Office.context.mailbox.item;
  var fromAddr = "";

  getAsyncP(function (cb) { item.from.getAsync(cb); })
    .then(function (from) {
      fromAddr = ((from && from.emailAddress) || "").toLowerCase();
      if (fromAddr === SUPPORT_ADDRESS.toLowerCase()) return null; // already from support

      return Promise.all([
        getAsyncP(function (cb) { item.to.getAsync(cb); }),
        getAsyncP(function (cb) { item.cc.getAsync(cb); }),
        getAsyncP(function (cb) { item.bcc.getAsync(cb); }),
        getAsyncP(function (cb) { item.body.getAsync(Office.CoercionType.Text, cb); })
          .catch(function () { return ""; })
      ]);
    })
    .then(function (res) {
      if (!res) { event.completed({ allowEvent: true }); return; }

      var recipients = [].concat(res[0] || [], res[1] || [], res[2] || []);
      var body = (res[3] || "").toLowerCase();

      var external = recipients.some(function (r) {
        var a = (r.emailAddress || "").toLowerCase();
        return a.indexOf("@") > 0 && INTERNAL_DOMAINS.indexOf(domainOf(a)) === -1;
      });
      var supportThread = SUPPORT_MARKERS.some(function (m) {
        return body.indexOf(m.toLowerCase()) >= 0;
      });

      if (!external && !supportThread) { event.completed({ allowEvent: true }); return; }

      var reason = supportThread
        ? "זו תשובה למייל שנשלח לתמיכה."
        : "המייל נשלח ללקוח מחוץ לחברה.";
      event.completed({
        allowEvent: false,
        errorMessage:
          "שימי לב: את שולחת מ-" + (fromAddr || "הכתובת הפרטית") + "\n" +
          reason + "\n" +
          "כדי לשלוח מהתמיכה: Don't send, ואז לשנות את From ל-" + SUPPORT_ADDRESS + "."
      });
    })
    .catch(function () {
      // Never block sending because of an add-in error.
      event.completed({ allowEvent: true });
    });
}

// Ribbon button: shows which address the mail is going out from.
function showSender(event) {
  var item = Office.context.mailbox.item;
  item.from.getAsync(function (r) {
    var addr = r.status === Office.AsyncResultStatus.Succeeded && r.value ? r.value.emailAddress : "?";
    item.notificationMessages.replaceAsync("senderCheck", {
      type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
      message: "Sending from: " + addr,
      icon: "Icon.16x16",
      persistent: false
    }, function () { event.completed(); });
  });
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
Office.actions.associate("showSender", showSender);
