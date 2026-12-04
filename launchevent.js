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
  // Watchdog: if the check takes too long, stop and let the user decide instead of hanging.
  var stage = "start";
  var finished = false;
  var origCompleted = event.completed.bind(event);
  event = { completed: function (opts) { if (finished) return; finished = true; origCompleted(opts); } };
  setTimeout(function () {
    event.completed({ allowEvent: false, errorMessage: "The sender check did not finish in time. Please make sure the From address is correct before sending. (stage: " + stage + ")" });
  }, 6000);

  var item = Office.context.mailbox.item;
  var fromAddr = "";

  stage = "from";
  getAsyncP(function (cb) { item.from.getAsync(cb); })
    .then(function (from) {
      fromAddr = ((from && from.emailAddress) || "").toLowerCase();
      if (fromAddr === SUPPORT_ADDRESS.toLowerCase()) return null; // already from support

      stage = "recipients+body";
      return Promise.all([
        getAsyncP(function (cb) { item.to.getAsync(cb); }).then(function (v) { stage += " to-ok"; return v; }),
        getAsyncP(function (cb) { item.cc.getAsync(cb); }).then(function (v) { stage += " cc-ok"; return v; }),
        getAsyncP(function (cb) { item.bcc.getAsync(cb); }).then(function (v) { stage += " bcc-ok"; return v; }),
        getAsyncP(function (cb) { item.body.getAsync(Office.CoercionType.Text, cb); })
          .then(function (v) { stage += " body-ok"; return v; })
          .catch(function () { return ""; })
      ]);
    })
    .then(function (res) {
      stage = "decide";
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
        ? "This is a reply to an email that was sent to support."
        : "This email is going to an external recipient (customer)."
      event.completed({
        allowEvent: false,
        errorMessage:
          "Heads up: this email is being sent from " + (fromAddr || "your private address") + ", not from support.\n" +
          reason + "\n" +
          "To fix: click Don't send and change the From field to " + SUPPORT_ADDRESS + "."
      });
    })
    .catch(function (e) {
      event.completed({ allowEvent: false, errorMessage: "The sender check failed. Please make sure the From address is correct before sending. (" + stage + "): " + (e && (e.message || e.name) || e) });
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

function registerHandlers() {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
  Office.actions.associate("showSender", showSender);
}
registerHandlers();
Office.onReady(function () { registerHandlers(); });
