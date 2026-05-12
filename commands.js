"use strict";

// ===== 定数 =====
const BIZINFO_ADDRESS = "BIZINFO_PLATFORM@marubeni.com";
const BIZINFO_DISPLAY = "BIZINFO_PLATFORM";

// ダイアログのURL（Azure Static Web AppsのURLに置換すること）
const DIALOG_URL = "https://【Azure Static Web AppsのURL】/dialog.html";

Office.onReady(() => {});

/**
 * OnMessageSend イベントハンドラ（Smart Alerts）
 *
 * 【動作フロー】
 * ① BIZINFOが宛先に含まれているか確認
 *    → 含まれていれば何もせず送信続行
 * ② 含まれていなければ、Mailbox 1.14以上かどうかで分岐：
 *    [1.14以上] displayDialog でYes/Noダイアログを表示
 *       → Yes: CCに追加 → 送信キャンセル → 「追加しました、再送信してください」
 *       → No : そのまま送信続行
 *    [1.14未満] SendMode="PromptUser" によるフォールバック
 *       → CCに追加 → 送信キャンセル → Outlookネイティブの選択肢を表示
 */
async function onMessageSendHandler(event) {
  try {
    const item = Office.context.mailbox.item;

    // ① すでに宛先に含まれていれば送信続行
    const hasBizinfo = await checkHasBizinfoRecipient(item);
    if (hasBizinfo) {
      event.completed({ allowEvent: true });
      return;
    }

    // ② Mailbox 1.14以上かどうか確認
    const supports114 = Office.context.requirements &&
      Office.context.requirements.isSetSupported("Mailbox", "1.14");

    if (supports114) {
      // === Mailbox 1.14以上：displayDialog でYes/Noを出す ===
      await handleWithDialog(event, item);
    } else {
      // === Mailbox 1.14未満：PromptUser フォールバック ===
      await handleWithPromptUser(event, item);
    }

  } catch (error) {
    console.error("onMessageSendHandler error:", error);
    // 予期しないエラーは送信を止めない（安全側）
    event.completed({ allowEvent: true });
  }
}

/**
 * 【Mailbox 1.14以上】displayDialog を使ったYes/No確認
 */
function handleWithDialog(event, item) {
  return new Promise((resolve) => {
    Office.context.ui.displayDialog(
      DIALOG_URL,
      { height: 30, width: 30, displayInIframe: true },
      (asyncResult) => {
        if (asyncResult.status === Office.AsyncResultStatus.Failed) {
          // ダイアログが開けなかった場合はフォールバックへ
          console.warn("displayDialog failed, falling back to PromptUser");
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
              // Yes → CC追加 → 送信キャンセル → メッセージ表示
              const addResult = await addBizinfoCCAsync(item);
              if (addResult.status === Office.AsyncResultStatus.Succeeded) {
                event.completed({
                  allowEvent: false,
                  errorMessage:
                    "Cc に BIZINFO_PLATFORM を追加しました。\n" +
                    "内容をご確認のうえ、もう一度［送信］ボタンを押してください。",
                });
              } else {
                event.completed({
                  allowEvent: false,
                  errorMessage:
                    "CC の追加に失敗しました。\n" +
                    "Cc に「BIZINFO_PLATFORM@marubeni.com」を手動で追加してから再送信してください。",
                });
              }
            } else {
              // No → そのまま送信続行
              event.completed({ allowEvent: true });
            }
            resolve();
          }
        );

        // ダイアログが閉じられた場合（×ボタンなど）は送信続行
        dialog.addEventHandler(
          Office.EventType.DialogEventReceived,
          (eventArg) => {
            // 12006 = ダイアログが閉じられた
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
 * CCに自動追加 → allowEvent:false → Outlookが「それでも送信する／キャンセル」を表示
 */
async function handleWithPromptUser(event, item) {
  const addResult = await addBizinfoCCAsync(item);
  if (addResult.status === Office.AsyncResultStatus.Succeeded) {
    event.completed({
      allowEvent: false,
      errorMessage:
        "Cc に BIZINFO_PLATFORM を追加しました。\n" +
        "内容をご確認のうえ、もう一度［送信］ボタンを押してください。\n" +
        "（「それでも送信する」を選ぶと追加なしで送信されます）",
    });
  } else {
    event.completed({
      allowEvent: false,
      errorMessage:
        "BIZINFO_PLATFORM が宛先に含まれていません。\n" +
        "Cc に「BIZINFO_PLATFORM@marubeni.com」を追加してから再送信してください。",
    });
  }
}

// ===== ヘルパー関数 =====

/**
 * To / Cc / Bcc に BIZINFO_PLATFORM が含まれているか確認
 * VBAの HasBizinfoRecipient に相当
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
            // 表示名で判定（VBAの recp.Name に相当）
            (r.displayName || "").toLowerCase() === BIZINFO_DISPLAY.toLowerCase() ||
            // SMTPアドレスで判定（VBAの GetSmtpAddress に相当）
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
        resolve([]); // エラー時は空配列で続行
      }
    });
  });
}

/**
 * CC に BIZINFO_PLATFORM を追加する
 * VBAの mail.Recipients.Add + recp.Type = olCC に相当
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