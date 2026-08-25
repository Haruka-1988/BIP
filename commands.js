"use strict";

// ===== Constants =====
const BIZINFO_ADDRESS = "BIZINFO_PLATFORM@marubeni.com";
const BIZINFO_DISPLAY = "BIZINFO_PLATFORM";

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

    // Add BIZINFO_PLATFORM to Cc, then show a prompt (Send Anyway / Don't Send)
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

  } catch (error) {
    console.error("onMessageSendHandler error:", error);
    event.completed({ allowEvent: true });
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
