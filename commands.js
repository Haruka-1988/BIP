"use strict";

const BIZINFO_ADDRESS = "BIZINFO_PLATFORM@marubeni.com";
const BIZINFO_DISPLAY = "BIZINFO_PLATFORM";
const DIALOG_URL = "https://red-field-007f06b10.7.azurestaticapps.net/dialog.html";

Office.onReady(() => {});

async function onMessageSendHandler(event) {
  try {
    const item = Office.context.mailbox.item;

    const hasBizinfo = await checkHasBizinfoRecipient(item);
    if (hasBizinfo) {
      event.completed({ allowEvent: true });
      return;
    }

    await handleWithDialog(event, item);

  } catch (error) {
    console.error("onMessageSendHandler error:", error);
    event.completed({
      allowEvent: false,
      errorMessage: "アドイン内でエラーが発生しました: " + error.message,
    });
  }
}

function handleWithDialog(event, item) {
  return new Promise((resolve) => {
    Office.context.ui.displayDialogAsync(
      DIALOG_URL,
      { height: 30, width: 30 },
      (asyncResult) => {
        if (asyncResult.status === Office.AsyncResultStatus.Failed) {
          console.error("displayDialogAsync failed:", asyncResult.error);
          event.completed({
            allowEvent: false,
            errorMessage:
              "DEBUG: dialog failed. Code=" + asyncResult.error.code +
              " Message=" + asyncResult.error.message,
          });
          resolve();
          return;
        }

        const dialog = asyncResult.value;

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
                    "Cc への追加に失敗しました。手動で「BIZINFO_PLATFORM@marubeni.com」を追加してください。",
                });
              }
            } else {
              // No -> 追加せずそのまま送信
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

if (typeof Office.actions !== "undefined") {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}
globalThis.onMessageSendHandler = onMessageSendHandler;