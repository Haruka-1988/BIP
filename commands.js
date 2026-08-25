"use strict";

// ===== Constants =====
const BIZINFO_ADDRESS = "BIZINFO_PLATFORM@marubeni.com";
const BIZINFO_DISPLAY = "BIZINFO_PLATFORM";
const SETTING_KEY = "bizinfo_add_cc_enabled";

Office.onReady(() => {});

/**
 * OnMessageSend event handler (Smart Alerts)
 * No dialog is opened here. It just reads the saved setting
 * (from the task pane checkbox) and adds Cc automatically if enabled.
 */
async function onMessageSendHandler(event) {
  try {
    const item = Office.context.mailbox.item;

    const hasBizinfo = await checkHasBizinfoRecipient(item);
    if (hasBizinfo) {
      event.completed({ allowEvent: true });
      return;
    }

    const enabled = await loadSettingAsync(item);

    if (!enabled) {
      event.completed({ allowEvent: true });
      return;
    }

    const addResult = await addBizinfoCCAsync(item);
    if (addResult.status !== Office.AsyncResultStatus.Succeeded) {
      event.completed({
        allowEvent: false,
        errorMessage:
          "BIZINFO_PLATFORM の Cc への追加に失敗しました。\n" +
          "手動で「BIZINFO_PLATFORM@marubeni.com」を Cc に追加してから再送信してください。\n" +
          "（追加せずに送信する場合は「それでも送信」を選択してください）",
      });
      return;
    }

    event.completed({ allowEvent: true });

  } catch (error) {
    console.error("onMessageSendHandler error:", error);
    event.completed({ allowEvent: true });
  }
}

// ===== Helper functions =====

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

function addBizinfoCCAsync(item) {
  return new Promise((resolve) => {
    item.cc.addAsync(
      [{ displayName: BIZINFO_DISPLAY, emailAddress: BIZINFO_ADDRESS }],
      (result) => resolve(result)
    );
  });
}

/**
 * Load the checkbox setting saved by taskpane.js (default: true)
 */
function loadSettingAsync(item) {
  return new Promise((resolve) => {
    try {
      item.loadCustomPropertiesAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          const props = result.value;
          const val = props.get(SETTING_KEY);
          resolve(val === "false" ? false : true);
        } else {
          resolve(true);
        }
      });
    } catch (e) {
      resolve(true);
    }
  });
}

// ===== Global registration (required for LaunchEvent to call this function) =====
if (typeof Office.actions !== "undefined") {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}
globalThis.onMessageSendHandler = onMessageSendHandler;