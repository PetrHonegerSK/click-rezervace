// CLICK Rezervace – otevre SKODA CLICK v prohlizeci po kliknuti na tlacitko.
const CLICK_URL = "https://skodaclick.skoda-auto.com/";

function openClick(event) {
  try {
    Office.context.ui.openBrowserWindow(CLICK_URL);
  } catch (e) {
    window.open(CLICK_URL, "_blank");
  }
  event.completed();
}

Office.onReady(function () {
  if (Office.actions && Office.actions.associate) {
    Office.actions.associate("openClick", openClick);
  }
});

window.openClick = openClick;
