const NCODES = []; // 新着通知を受け取りたい小説コード
const SHEET_NAME = "シート1";
const LINE_USER_ID = "YOUR LINE USER ID"
const CHANNEL_ACCESS_TOKEN = "YOUR CHANNEL ACCESS TOKEN";

function formatData(data) {
  const formattedData = {};
  for (let i = 0; i < data.length; i++) {
    formattedData[data[i][0]] = { row: i + 1, title: data[i][1], lastupDate: formatDate(data[i][2]), numEpisodes: data[i][3] };
  }
  return formattedData;
}

function formatDate(str_date) {
  const date = new Date(str_date);
  const formatted_date = Utilities.formatDate(date, "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss");
  return formatted_date;
}

function getNewNovels(sheet, formattedData) {
  const newNovels = [];

  for (ncode of NCODES) {
    const response =  UrlFetchApp.fetch(`https://api.syosetu.com/novelapi/api/?ncode=${ncode}&out=json&of=t-gl-ga`);
    const result = JSON.parse(response.getContentText());
    const [title, lastupDate, numEpisodes] = [result[1].title, result[1].general_lastup, result[1].general_all_no];

    if (ncode in formattedData) {
      if (lastupDate > formattedData[ncode].lastupDate) {
        updateSheet(sheet, formattedData[ncode].row, lastupDate, col=3);
        updateSheet(sheet, formattedData[ncode].row, numEpisodes, col=4);
        const urls = []
        for (let n = formattedData[ncode].numEpisodes + 1; n <= numEpisodes; n++) {
          urls.push(`https://ncode.syosetu.com/${ncode}/${n}`)
        }
        newNovels.push({title: title, urls: urls});
      }
    } else {
      sheet.appendRow([ncode, title, lastupDate, numEpisodes]);
      newNovels.push({title: title, urls: [`https://ncode.syosetu.com/${ncode}/${numEpisodes}`]});
    }
  }

  return newNovels;
}

function updateSheet(sheet, row, value, col=3) {
  sheet.getRange(row, col).setValue(value);
}

function sendNotification(newNovels) {
  const url = "https://api.line.me/v2/bot/message/push";

  const message = createMessage(newNovels);
  const payload = {
    to: LINE_USER_ID,
    messages: [
      {
        type: "text",
        text: message
      }
    ]
  };

  const options = {
    method: "post",
    headers: {
      "Content-Type": "application/json; charset=UTF-8",
      "Authorization": "Bearer " + CHANNEL_ACCESS_TOKEN
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const res =  UrlFetchApp.fetch(url, options);
  Logger.log(res.getResponseCode());
  Logger.log(res.getContentText());
}

function createMessage(newNovels) {
  let message = ""

  for (const newNovel of newNovels) {
    message += `・${newNovel.title}`;
    for (const url of newNovel.urls) {
      message += `\n${url}`;
    }
    message += "\n\n";
  }

  return message
}

function myFunction() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const formattedData = formatData(data);
  const newNovels =  getNewNovels(sheet, formattedData);
  Logger.log(`Number of new novels: ${newNovels.length}`);

  if (newNovels.length > 0) {
     sendNotification(newNovels);
  }
}

