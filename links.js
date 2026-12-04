/* Central link catalog (allow-list). Only these keys can be opened. */
var MAIL_LINKS = {
  scms: { url: "https://scms.siemens.cloud/home", title: "Signature Management (SCMS)" },
  newRequest: { url: "https://myit.siemens.com/myitportal?id=emp_taxonomy_topic&topic_id=25ec60981b0dce904416bb798b4bcb5d", title: "New mail service request" },
  myServices: { url: "https://myit.siemens.com/myitportal?id=services&category=services%20%26%20products", title: "My mail services (change/cancel)" }
};

var DIALOG_SIZE = { height: 80, width: 60 };

/* Opens a catalog link in an Outlook dialog. The dialog must start on the add-in domain (dialog.html), which then redirects. */
function openMailLinkInOutlook(key, onClosed) {
  var done = onClosed || function () {};
  if (!MAIL_LINKS[key]) { done(); return; }
  if (!Office.context.requirements.isSetSupported("DialogApi", "1.1")) { openMailLinkInBrowser(key); done(); return; }
  var base = window.location.href.replace(/[^\/]*([?#].*)?$/, "");
  Office.context.ui.displayDialogAsync(
    base + "dialog.html?target=" + encodeURIComponent(key),
    { height: DIALOG_SIZE.height, width: DIALOG_SIZE.width, promptBeforeOpen: false },
    function (result) {
      if (result.status !== Office.AsyncResultStatus.Succeeded) { openMailLinkInBrowser(key); done(); return; }
      result.value.addEventHandler(Office.EventType.DialogEventReceived, function () { done(); });
    });
}

/* Fallback: default browser */
function openMailLinkInBrowser(key) {
  var link = MAIL_LINKS[key];
  if (!link) return;
  if (Office.context.requirements.isSetSupported("OpenBrowserWindowApi", "1.1")) { Office.context.ui.openBrowserWindow(link.url); }
  else { window.open(link.url, "_blank", "noopener"); }
}
