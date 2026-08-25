"use strict";

const SETTING_KEY = "bizinfo_add_cc_enabled";

Office.onReady(() => {
  const chk = document.getElementById("chkAddCc");
  const status = document.getElementById("status");

  loadSetting((value) => {
    chk.checked = value !== false;
  });

  chk.addEventListener("change", () => {
    saveSetting(chk.checked, () => {
      status.textContent = chk.checked
        ? "設定を保存しました（追加する）"
        : "設定を保存しました（追加しない）";
      setTimeout(() => { status.textContent = ""; }, 2000);
    });
  });
});

function loadSetting(callback) {
  try {
    Office.context.mailbox.item.loadCustomPropertiesAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        const props = result.value;
        const val = props.get(SETTING_KEY);
        callback(val === "false" ? false : true);
      } else {
        callback(true);
      }
    });
  } catch (e) {
    callback(true);
  }
}

function saveSetting(value, callback) {
  try {
    Office.context.mailbox.item.loadCustomPropertiesAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        const props = result.value;
        props.set(SETTING_KEY, value ? "true" : "false");
        props.saveAsync(() => {
          if (callback) callback();
        });
      } else {
        if (callback) callback();
      }
    });
  } catch (e) {
    if (callback) callback();
  }
}