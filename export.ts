function exportSearchToSheet() {
  // Вставьте сюда ваш поисковый запрос из строки поиска Gmail:
const QUERY = '("application" OR "applying" OR "interview" OR "offer" OR "hiring" OR "recruiter" OR "candidate" OR "resume" OR "cv" OR "on hold" OR "position" OR "role") -from:nebius.com -from:academy.nebius.com -from:zoom.us -from:slack.com -from:gitlab.com -from:analyticsvidhya.com -from:glassdoor.com -from:kaggle.com -from:notion.so -from:clickhouse.com -from:wandb.ai -subject:"webinar" -subject:"newsletter" -subject:"trial" -subject:"new device logged into" -subject:"competition launch"';
  const SHEET_NAME = 'Export';

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  } else {
    sheet.clear();
  }

  sheet.appendRow(['Date', 'Sender', 'Subject', 'Snippet']);

  const threads = GmailApp.search(QUERY, 0, 100);
  threads.forEach(thread => {
    const messages = thread.getMessages();
    const firstMsg = messages[0];
    const lastMsg = messages[messages.length - 1];
    const snippet = lastMsg.getPlainBody().replace(/\s+/g, ' ').trim().slice(0, 300);

    sheet.appendRow([
      Utilities.formatDate(firstMsg.getDate(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      firstMsg.getFrom(),
      firstMsg.getSubject(),
      snippet
    ]);
  });
}