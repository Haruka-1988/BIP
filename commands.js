"use strict";

const BIZINFO_ADDRESS = "BIZINFO_PLATFORM@marubeni.com";
const BIZINFO_DISPLAY = "BIZINFO_PLATFORM";

Office.onReady(() => {});

/**
 * OnMessageSend event handler
 * Cc追加はタスクペイン側で完了しているため、送信時は何もしない（そのまま送信）
 */
async function onMessageSendHandler(event) {
  try {
    // 何もチェック・追加しない。ユーザーが画面上で確認した状態のまま送信する
    event.completed({ allowEvent: true });
  } catch (error) {
    console.error("onMessageSendHandler error:", error);
    event.completed({ allowEvent: true });
  }
}

if (typeof Office.actions !== "undefined") {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}
globalThis.onMessageSendHandler = onMessageSendHandler;
