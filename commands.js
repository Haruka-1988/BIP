"use strict";

// ===== Constants =====
const BIZINFO_ADDRESS = "BIZINFO_PLATFORM@marubeni.com";
const BIZINFO_DISPLAY = "BIZINFO_PLATFORM";
const DIALOG_URL = "https://red-field-007f06b10.7.azurestaticapps.net/dialog.html";

Office.onReady(() => {});

/**
 * OnMessageSend event handler (Smart Alerts)
 */
async function onMessageSendHandler(event) {
  try {
    const item = Office.context.mailbox.item;

    // Open the dialog immediately (no await before this, to avoid popup blocking)
    await handleWithDialog(event, item);

  } catch (error) {
    console.error("onMessageSendHandler error:", error);
    event.completed({ allowEvent: true });
  }
}

/**
 * Show Yes/No dialog immediately, then check/add Cc after user responds
 */
function handleWithDialog(event, item) {
  return new Promise((resolve) => {
    Office.context.ui.displayDialogAsync(
      DIALOG_URL,
      { height: 30, width: 30 },
      (asyncResult) => {
        if (asyncResult.status === Office.AsyncResultStatus.Failed) {
          console.error("displayDialogAsync failed:", asyncResult.error);
          // If dialog fails to open, allow sending as-is (fail-safe)
          event.completed({ allowEvent: true });
          resolve();
          return;
        }

        const dialog = asyncResult.value
