"use strict";

const BIZINFO_ADDRESS = "BIZINFO_PLATFORM@marubeni.com";
const BIZINFO_DISPLAY = "BIZINFO_PLATFORM";
const SETTING_KEY = "bizinfo_add_cc_enabled";

Office.onReady(() => {
  const chk = document.getElementById("chkAddCc");
  const status = document.getElementById("status");

  // When the task pane is opened, check the current Cc list
  checkHasBizinfoRecipient().then((hasBizinfo) => {
    chk.checked = hasBizinfo;
    // If not present in Cc, add it by default
    if (!hasBizinfo) {
      addBizinfoCC(() => {
        chk.checked = true;
        saveSetting(true);
        status.textContent = "BIZINFO_PLATFORM has been added to Cc";
        setTimeout(() => { status.textContent = ""; }, 2000);
      });
    } else {
      saveSetting(true);
    }
  });

  chk.addEventListener("change", () => {
    if (chk.checked) {
      addBizinfoCC(() => {
        saveSetting(true);
        status.textContent = "Added to Cc";
        setTimeout(() => { status.textContent = ""; }, 2000);
      });
    } else {
      removeBizinfoCC(() => {
        saveSetting(false);
        status.textContent = "Removed from Cc";
        setTimeout(() => { status.textContent = ""; }, 2000);
      });
    }
  });
});

/**
 * Add BIZINFO_PLATFORM to Cc
 */
function addBizinfoCC(callback) {
  Office.context.mailbox.item.cc.addAsync(
    [{ displayName: BIZINFO_DISPLAY, emailAddress: BIZINFO_ADDRESS }],
    () => { if (callback) callback(); }
  );
}

/**
 * Remove BIZINFO_PLATFORM from Cc
 */
function removeBizinfoCC(callback) {
  Office.context.mailbox.item.cc.getAsync((result) => {
    if (result.status !== Office.AsyncResultStatus.Succeeded) {
      if (callback) callback();
      return;
    }
    const list = result.value || [];
    const target = list.find(
      (r) =>
        (r.displayName || "").toLowerCase() === BIZINFO_DISPLAY.toLowerCase() ||
        (r.emailAddress || "").toLowerCase() === BIZINFO_ADDRESS.toLowerCase()
    );
    if (!target) {
      if (callback) callback();
      return;
    }
    Office.context.mailbox.item.cc.removeAsync([target.key ? target.key : target.emailAddress], () => {
      if (callback) callback();
    });
  });
}

/**
 * Check whether BIZINFO_PLATFORM is currently in Cc
 */
function checkHasBizinfoRecipient() {
  return new Promise((resolve) => {
    Office.context.mailbox.item.cc.getAsync((result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        resolve(false);
        return;
      }
      const list = result.value || [];
      const found = list.some(
        (r) =>
          (r.displayName || "").toLowerCase() === BIZINFO_DISPLAY.toLowerCase() ||
          (r.emailAddress || "").toLowerCase() === BIZINFO_ADDRESS.toLowerCase()
      );
      resolve(found);
    });
  });
}

function saveSetting(value, callback) {
  try {
    Office.context.mailbox.item.loadCustomPropertiesAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        const props = result.value;
        props.set(SETTING_KEY, value ? "true" : "false");
        props.saveAsync(() => { if (callback) callback(); });
      } else {
        if (callback) callback();
      }
    });
  } catch (e) {
    if (callback) callback();
  }
}
