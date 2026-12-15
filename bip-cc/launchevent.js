// Outlook New / Classic 両対応: 新規メール作成・返信・転送開始時に Cc へ自動追加
var TARGET_CC_DISPLAY_NAME = "BIZINFO_PLATFORM";
var TARGET_CC_EMAIL = "BIZINFO_PLATFORM@marubeni.com";

function onNewMessageComposeHandler(event) {
  try {
    var item = Office.context && Office.context.mailbox && Office.context.mailbox.item;
    if (!item || !item.cc || !item.cc.getAsync || !item.cc.addAsync) {
      event.completed();
      return;
    }

    item.cc.getAsync(function (getResult) {
      if (getResult.status !== Office.AsyncResultStatus.Succeeded) {
        event.completed();
        return;
      }

      var existingRecipients = getResult.value || [];
      var targetLower = TARGET_CC_EMAIL.toLowerCase();
      var alreadyInCc = false;

      for (var i = 0; i < existingRecipients.length; i++) {
        var addr = existingRecipients[i] && existingRecipients[i].emailAddress;
        if (addr && addr.toLowerCase() === targetLower) {
          alreadyInCc = true;
          break;
        }
      }

      if (alreadyInCc) {
        event.completed();
        return;
      }

      item.cc.addAsync(
        [
          {
            displayName: TARGET_CC_DISPLAY_NAME,
            emailAddress: TARGET_CC_EMAIL
          }
        ],
        function (addResult) {
          if (addResult.status !== Office.AsyncResultStatus.Succeeded) {
            console.error("BIP Auto CC addAsync failed:", addResult.error);
          }
          event.completed();
        }
      );
    });
  } catch (err) {
    console.error("BIP Auto CC error:", err);
    event.completed();
  }
}

Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
