/* global Office, console */

// Required for Outlook on the web / New Outlook (HTML runtime)
Office.onReady();

var TARGET_CC_DISPLAY_NAME = "BIZINFO_PLATFORM";
var TARGET_CC_EMAIL = "BIZINFO_PLATFORM@marubeni.com";

function notifyError(item, msg) {
  try {
    if (item && item.notificationMessages && item.notificationMessages.replaceAsync) {
      item.notificationMessages.replaceAsync("bipAutoCcErr", {
        type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
        message: "BIP Auto CC Error: " + msg
      });
    }
  } catch (e) {
    // ignore
  }
}

function onNewMessageComposeHandler(event) {
  try {
    var item = Office.context && Office.context.mailbox && Office.context.mailbox.item;
    if (!item || !item.cc || !item.cc.getAsync || !item.cc.addAsync) {
      event.completed();
      return;
    }

    item.cc.getAsync(function (getResult) {
      if (getResult.status !== Office.AsyncResultStatus.Succeeded) {
        notifyError(item, getResult.error ? getResult.error.message : "cc.getAsync failed");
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
            notifyError(item, addResult.error ? addResult.error.message : "cc.addAsync failed");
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
