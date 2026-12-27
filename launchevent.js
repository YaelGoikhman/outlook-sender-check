/*
 * Support Sender Check - Outlook Smart Alerts add-in
 * Runs before every send and shows "Send anyway" / "Don't send" when:
 *  1. the text written in this email contains a brand signature
 *     (e.g. "Nestor Support Team") but From is not that brand's address, or
 *  2. From is not a support address, and the email goes to an external
 *     recipient or belongs to a thread that involved a support address.
 */

// ===================== SETTINGS =====================
// signature: emails containing this text must be sent from this address.
var SUPPORT_BRANDS = [
  { address: "support@cadysolutions.com", signature: null },
  { address: "support@nestorpcb.com", signature: "Nestor Support Team" }
];
// Organization domains - anyone outside these is a customer.
var INTERNAL_DOMAINS = ["cadysolutions.com", "nestorpcb.com"];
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

// Where the quoted earlier emails start, so a signature in the history
// is not mistaken for the signature of the email being sent.
var QUOTE_STARTS = [
  /(^|\n)[ \t*]*(from|\u05de\u05d0\u05ea)[ \t*]*:[^\n]*\n([^\n]*\n){0,3}?[ \t*]*(sent|date|to|\u05e0\u05e9\u05dc\u05d7|\u05ea\u05d0\u05e8\u05d9\u05da|\u05d0\u05dc)[ \t*]*:/i,
  /(^|\n)[ \t]*-+ ?original message ?-+/i,
  /(^|\n)[ \t]*on [^\n]+(\n[^\n]+)?wrote:/i
];

function newTextOf(body) {
  var end = body.length;
  QUOTE_STARTS.forEach(function (re) {
    var i = body.search(re);
    if (i >= 0 && i < end) end = i;
  });
  return body.substring(0, end);
}

function normalize(text) {
  return text.replace(/\s+/g, " ").toLowerCase();
}

// Returns the warning text, or null when the email may go out.
function checkSender(fromAddr, recipients, rawBody) {
  var body = (rawBody || "").replace(/\r\n?/g, "\n");
  var newText = normalize(newTextOf(body));

  // Rule 1: signature decides the address, whoever the recipients are.
  var signed = SUPPORT_BRANDS.filter(function (b) {
    return b.signature && newText.indexOf(normalize(b.signature)) >= 0;
  });
  if (signed.length) {
    if (signed.some(function (b) { return b.address === fromAddr; })) return null;
    return "Heads up: this email is being sent from " + (fromAddr || "an unknown address") + ".\n" +
      "It is signed \"" + signed[0].signature + "\", so it should go out from " + signed[0].address + ".\n" +
      "To fix: click Don't send and change the From field to " + signed[0].address + ".";
  }

  // Rule 2: customers and support threads get a support address.
  if (SUPPORT_BRANDS.some(function (b) { return b.address === fromAddr; })) return null;

  var external = recipients.some(function (r) {
    var a = (r.emailAddress || "").toLowerCase();
    return a.indexOf("@") > 0 && INTERNAL_DOMAINS.indexOf(domainOf(a)) === -1;
  });
  // The support address mentioned first belongs to the latest email in the thread.
  var lower = body.toLowerCase();
  var thread = SUPPORT_BRANDS.filter(function (b) { return lower.indexOf(b.address) >= 0; })
    .sort(function (x, y) { return lower.indexOf(x.address) - lower.indexOf(y.address); })[0];
  if (!external && !thread) return null;

  return "Heads up: this email is being sent from " + (fromAddr || "your private address") + ", not from support.\n" +
    (thread
      ? "This is a reply to an email that was sent to support."
      : "This email is going to an external recipient (customer).") + "\n" +
    "To fix: click Don't send and change the From field to " +
    (thread ? thread.address : SUPPORT_BRANDS.map(function (b) { return b.address; }).join(" or ")) + ".";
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
      stage = "recipients+body";
      return Promise.all([
        getAsyncP(function (cb) { item.to.getAsync(cb); }).then(function (v) { stage += " to-ok"; return v; }),
        getAsyncP(function (cb) { item.cc.getAsync(cb); }).then(function (v) { stage += " cc-ok"; return v; }),
        getAsyncP(function (cb) { item.bcc.getAsync(cb); }).then(function (v) { stage += " bcc-ok"; return v; }),
        getAsyncP(function (cb) { item.body.getAsync(Office.CoercionType.Text, cb); })
          .then(function (v) { stage += " body-ok"; return v; })
      ]);
    })
    .then(function (res) {
      stage = "decide";
      var warning = checkSender(fromAddr, [].concat(res[0] || [], res[1] || [], res[2] || []), res[3]);
      event.completed(warning ? { allowEvent: false, errorMessage: warning } : { allowEvent: true });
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
