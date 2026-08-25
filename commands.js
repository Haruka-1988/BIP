"use strict";

// ===== Constants =====
const BIZINFO_ADDRESS = "BIZINFO_PLATFORM@marubeni.com";
const BIZINFO_DISPLAY = "BIZINFO_PLATFORM";

// Dialog URL
const DIALOG_URL = "https://red-field-007f06b10.7.azurestaticapps.net/dialog.html";

Office.onReady(() => {});

/**
 * OnMessageSend event handler (Smart Alerts)
 */
async function onMessageSendHandler(event) {
  try {
    const item = Office.context.mailbox.item;

    // If BIZINFO_PLATFORM is already included, continue sending as-is
    const hasBizinfo = await checkHasBizinfoRecipient(item);
    if (hasBizinfo) {
      event.completed({ allowEvent: true });
      return;
    }

    // Always use the custom Yes/No dialog (version check removed)
    await handleWithDialog(event, item);

  } catch (error) {
    console.error("onMessageSendHandler error:", error);
    event.completed({
      allowEvent: false,
      errorMessage: "An error occurred in the add-in: " + error.message,
    });
  }
}

/**
 * Custom Yes/No confirmation using displayDialogAsync
 */
function handleWithDialog(event, item) {
  return new Promise((resolve) => {
    Office.context.ui.displayDialogAsync(
      DIALOG_URL,
      { height: 25, width: 25 },   // displayInIframe を削除
      (asyncResult) => {
        if (asyncResult.status === Office.AsyncResultStatus.Failed) {
          // デバッグ用：失敗理由を一時的に表示する
          console.error("displayDialogAsync failed:", asyncResult.error);
          event.completed({
            allowEvent: false,
            errorMessage:
              "DEBUG: displayDialogAsync failed. Code=" +
              (asyncResult.error ? asyncResult.error.code : "unknown") +
              " Message=" +
              (asyncResult.error ? asyncResult.error.message : "unknown"),
          });
          resolve();
          return;
        }

        const dialog = asyncResult.value;

        // Receive message from the dialog
        dialog.addEventHandler(
          Office.EventType.DialogMessageReceived,
          async (messageArg) => {
            dialog.close();

            if (messageArg.message === "yes") {
              const addResult = await addBizinfoCCAsync(item);
              if (addResult.status === Office.AsyncResultStatus.Succeeded) {
                event.completed({ allowEvent: true });
              } else {
                event.completed({
                  allowEvent: false,
                  errorMessage:
                    "Failed to add BIZINFO_PLATFORM to Cc.\n" +
                    "Please add \"BIZINFO_PLATFORM@marubeni.com\" to Cc manually and resend.",
                });
              }
            } else {
              event.completed({ allowEvent: true });
            }
            resolve();
          }
        );

        dialog.addEventHandler(
          Office.EventType.DialogEventReceived,
          (eventArg) => {
            if (eventArg.error === 12006) {
              event.completed({ allowEvent: true });
              resolve();
            }
          }
        );
      }
    );
  });
}

/**
 * Fallback handling with PromptUser (used only if displayDialogAsync fails)
 */
async function handleWithPromptUser(event, item) {
  const addResult = await addBizinfoCCAsync(item);
  if (addResult.status === Office.AsyncResultStatus.Succeeded) {
    event.completed({
      allowEvent: false,
      errorMessage:
        "BIZINFO_PLATFORM has been added to Cc.\n" +
        "Please review the message and click [Send] again.\n" +
        "(Choose \"Send Anyway\" to send without adding it.)",
    });
  } else {
    event.completed({
      allowEvent: false,
      errorMessage:
        "BIZINFO_PLATFORM is not included in the recipients.\n" +
        "Please add \"BIZINFO_PLATFORM@marubeni.com\" to Cc and resend.",
    });
  }
}

// ===== Helper functions =====

/**
 * Check whether BIZINFO_PLATFORM is included in To / Cc / Bcc
 */
function checkHasBizinfoRecipient(item) {
  return new Promise((resolve, reject) => {
    Promise.all([
      getRecipientsAsync(item.to),
      getRecipientsAsync(item.cc),
      getRecipientsAsync(item.bcc),
    ])
      .then(([toList, ccList, bccList]) => {
        const all = [...toList, ...ccList, ...bccList];
        const found = all.some(
          (r) =>
            (r.displayName || "").toLowerCase() === BIZINFO_DISPLAY.toLowerCase() ||
            (r.emailAddress || "").toLowerCase() === BIZINFO_ADDRESS.toLowerCase()
        );
        resolve(found);
      })
      .catch(reject);
  });
}

/**
 * Wrapper to get recipients asynchronously
 */
function getRecipientsAsync(recipientsObj) {
  return new Promise((resolve) => {
    recipientsObj.getAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        resolve([]);
      }
    });
  });
}

/**
 * Add BIZINFO_PLATFORM to Cc
 */
function addBizinfoCCAsync(item) {
  return new Promise((resolve) => {
    item.cc.addAsync(
      [{ displayName: BIZINFO_DISPLAY, emailAddress: BIZINFO_ADDRESS }],
      (result) => resolve(result)
    );
  });
}

// ===== Global registration (required for LaunchEvent to call this function) =====
if (typeof Office.actions !== "undefined") {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}
globalThis.onMessageSendHandler = onMessageSendHandler;
