"use strict";

// ===== 定数 =====
const BIZINFO_ADDRESS = "BIZINFO_PLATFORM@marubeni.com";
const BIZINFO_DISPLAY = "BIZINFO_PLATFORM";

// ダイアログのURL
const DIALOG_URL = "https://red-field-007f06b10.7.azurestaticapps.net/dialog.html";

Office.onReady(() => {});

/**
 * OnMessageSend イベントハンドラ（Smart Alerts）
 */
async function onMessageSendHandler(event) {
  try {
    const item = Office.context.mailbox.item;

    // すでに宛先に含まれていれば何もせず送信続行
    const hasBizinfo = await checkHasBizinfoRecipient(item);
    if (hasBizinfo) {
      event.completed({ allowEvent: true });
      return;
    }

    // Mailbox 1.14以上かどうか確認
    const supports114 = Office.context.requirements &&
      Office.context.requirements.isSetSupported("Mailbox", "1.14");

    if (supports114) {
      // 1.14以上：displayDialogAsync でYes/Noを出す
      await handleWithDialog(event, item);
    } else {
      // 1.14未満：PromptUser フォールバック
      await handleWithPromptUser(event, item);
    }

} catch (error) {
  console.error("onMessageSendHandler error:", error);
  event.completed({
    // 本番運用時はTrueにしてOK
    allowEvent: false,
    errorMessage: "アドイン内でエラーが発生しました: " + error.message,
  });
}
}

/**
 * 【Mailbox 1.14以上】displayDialogAsync を使ったYes/No確認
 */
function handleWithDialog(event, item) {
  return new Promise((resolve) => {
    Office.context.ui.displayDialogAsync(
      DIALOG_URL,
      { height: 25, width: 25, displayInIframe: true },
      (asyncResult) => {
        if (asyncResult.status === Office.AsyncResultStatus.Failed) {
          // ダイアログが開けなかった場合はフォールバックへ
          handleWithPromptUser(event, item).then(resolve);
          return;
        }

        const dialog = asyncResult.value;

        // ダイアログからのメッセージを受け取る
        dialog.addEventHandler(
          Office.EventType.DialogMessageReceived,
          async (messageArg) => {
            dialog.close();

            if (messageArg.message === "yes") {
              // はい → CCに追加 → 送信キャンセル → メッセージ表示
              const addResult = await addBizinfoCCAsync(item);
              if (addResult.status === Office.AsyncResultStatus.Succeeded) {
                event.completed({
                  allowEvent: false,
                  errorMessage:
                    "BIZINFO_PLATFORM has been added to Cc.\n" +
                    "Please review the message and click [Send] again.",
                });
              } else {
                event.completed({
                  allowEvent: false,
                  errorMessage:
                    "Failed to add BIZINFO_PLATFORM to Cc.\n" +
                    "Please add \"BIZINFO_PLATFORM@marubeni.com\" to Cc manually and resend.",
                });
              }
            } else {
              // いいえ → そのまま送信続行
              event.completed({ allowEvent: true });
            }
            resolve();
          }
        );

        // ×ボタンでダイアログを閉じた場合は送信続行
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
 * 【Mailbox 1.14未満フォールバック】PromptUser を使った処理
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

// ===== ヘルパー関数 =====

/**
 * To / Cc / Bcc に BIZINFO_PLATFORM が含まれているか確認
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
 * Recipients を非同期取得するラッパー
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
 * CC に BIZINFO_PLATFORM を追加する
 */
function addBizinfoCCAsync(item) {
  return new Promise((resolve) => {
    item.cc.addAsync(
      [{ displayName: BIZINFO_DISPLAY, emailAddress: BIZINFO_ADDRESS }],
      (result) => resolve(result)
    );
  });
}

// ===== グローバル登録（LaunchEventから呼び出されるために必須）=====
if (typeof Office.actions !== "undefined") {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}
globalThis.onMessageSendHandler = onMessageSendHandler;
