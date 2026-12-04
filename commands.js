/* Ribbon menu functions */
function runOpen(key, event) {
  // Complete only after the dialog is closed, otherwise the runtime may unload and close the dialog
  openMailLinkInOutlook(key, function () { event.completed(); });
}
function openScms(event) { runOpen("scms", event); }
function openNewRequest(event) { runOpen("newRequest", event); }
function openMyServices(event) { runOpen("myServices", event); }

Office.onReady(function () {
  if (Office.actions && Office.actions.associate) {
    Office.actions.associate("openScms", openScms);
    Office.actions.associate("openNewRequest", openNewRequest);
    Office.actions.associate("openMyServices", openMyServices);
  }
});
