function sendConfirmation(e) {
  const email = e.values[1];
  const name = e.values[2];
  const answer = e.values[3];
const subject = "【テストイベント】申し込みを受け付けました";
let body;
if(answer==="参加"){
   body = name + " さん\n\n"
             + "テストイベントへの申し込みを受け付けました。\n"
             + "回答：" + answer + "\n\n"
             + "当日お会いできるのを楽しみにしています。";
}
else {
   body = name +"さん\n\n"
        +"回答:" + answer +"\n\n"
        + "ご回答ありがとうございました。またの機会にぜひご参加ください。";   
  }

  MailApp.sendEmail(email, subject, body);
  }
  function sendReminder() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ① イベント日を読み取る
  const eventDate = ss.getSheetByName("設定").getRange("B1").getValue();

  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  const tomorrowStr = Utilities.formatDate(tomorrow, "Asia/Tokyo", "yyyy/MM/dd");
  const eventDateStr = Utilities.formatDate(eventDate,"Asia/Tokyo", "yyyy/MM/dd");
  Logger.log("明日：" + tomorrowStr + " / イベント日：" + eventDateStr);
  if (eventDateStr !== tomorrowStr) return;


  // ③ 回答シートを読み取る
  const data = ss.getSheetByName("フォームの回答 1").getDataRange().getValues();

  // ④ 1行ずつ見て、「参加」の人にだけリマインドメールを送る
  for (let i = 1; i < data.length; i++) {
  const email = data[i][1];
  const name = data[i][2];
  const answer = data[i][3];

  if (answer === "参加") {
    const subject = "【リマインド】明日はテストイベントです";
    const body = name + " さん\n\n"
               + "イベント日が明日に迫りました。お会いできるのを楽しみに待っています。";
    MailApp.sendEmail(email, subject, body);
  }
  }
}
    
  
