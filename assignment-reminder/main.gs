function checkDeadlines() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();

  // 明日の日付を「2026/12/12」の形の文字列にする
  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  const tomorrowStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy/MM/dd");

  const threeDays = new Date();
threeDays.setDate(threeDays.getDate() + 3);
const threeDaysStr = Utilities.formatDate(threeDays, "Asia/Tokyo", "yyyy/MM/dd");

  let message = "";

  for (let i = 1; i < data.length; i++) {
    const name = data[i][0];
    const deadline = data[i][1];
    const submitted = data[i][2];

    if (!(deadline instanceof Date)) continue; // 日付でない行は飛ばす
    if (submitted) continue;


    const deadlineStr = Utilities.formatDate(deadline, "Asia/Tokyo", "yyyy/MM/dd");
    if (deadlineStr === tomorrowStr) {
      message += "・" + name + "（締切 " + deadlineStr + "）\n";
    }
    if (deadlineStr === threeDaysStr) {
  message += "・" + name + "（締切 " + deadlineStr + "・あと三日）\n";
}
  }

  if (message !== "") {
    const email = Session.getActiveUser().getEmail();
    MailApp.sendEmail(email, "【リマインド】締切が近い課題です。", "締切が近い課題です。\n\n" + message);
    Logger.log("メールを送信しました:\n" + message);
  } else {
    Logger.log("締切が近い課題はありません");
  }
}
