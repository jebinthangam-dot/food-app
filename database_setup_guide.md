# NutriTrack Pro - Google Sheet Database Setup Guide
## (கூகுள் ஷீட் கிளவுட் டேட்டாபேஸ் அமைக்கும் முறை)

Follow these simple steps to link your **NutriTrack Pro** application to a shared Google Sheet cloud database. This allows 5 people to use the app simultaneously from their own devices and sync expenses in real time.

---

### 🇺🇸 English Instructions

#### Step 1: Create a Google Sheet
1. Open [Google Sheets](https://sheets.google.com) and create a new blank spreadsheet.
2. Rename the sheet to **"NutriTrack DB"**.

#### Step 2: Add Apps Script Code
1. Click on **Extensions** in the top menu -> Select **Apps Script**.
2. Delete any existing code in the editor, and paste the **Google Apps Script Code** provided below.
3. Click the 💾 **Save** icon at the top of the Apps Script page.

#### Step 3: Deploy as Web Web App
1. Click the **Deploy** button on the top right -> Select **New deployment**.
2. Click the gear icon next to "Select type" and choose **Web app**.
3. Configure the settings exactly as follows:
   - **Description**: NutriTrack DB API
   - **Execute as**: **Me (your email)**
   - **Who has access**: **Anyone** *(Crucial! Otherwise other users cannot sync).*
4. Click **Deploy**. Google may prompt you to "Authorize access" -> Click **Authorize Access**, select your Gmail account, click **Advanced**, then click **Go to Untitled project (unsafe)** and click **Allow**.
5. Once deployed, copy the **Web app URL** (starts with `https://script.google.com/.../exec`).

#### Step 4: Link Web App URL to the App
1. Open the [NutriTrack Pro Web Application](file:///d:/New%20folder/index.html).
2. Click the **🔗 Cloud Database** button in the header.
3. Paste the copied URL into the **Google Sheets Web App API URL** box, and click **Connect & Sync**.
4. Share this URL with your 4 roommates so they can do the same!

---

### 🇮🇳 தமிழ் வழிமுறைகள் (Tamil Instructions)

#### படி 1: கூகுள் ஷீட்டை உருவாக்கவும்
1. [Google Sheets](https://sheets.google.com) இணையதளத்திற்குச் சென்று புதிய மாதாந்திர ஷீட்டை உருவாக்கவும்.
2. அதற்கு **"NutriTrack DB"** எனப் பெயரிடவும்.

#### படி 2: ஆப்ஸ் ஸ்கிரிப்ட் கோடைச் சேர்க்கவும்
1. மெனுவில் உள்ள **Extensions** என்பதைத் தேர்ந்தெடுத்து -> **Apps Script** கிளிக் செய்யவும்.
2. அங்கு ஏற்கனவே உள்ள கோடுகளை நீக்கிவிட்டு, கீழே கொடுக்கப்பட்டுள்ள **Google Apps Script Code**-ஐ நகலெடுத்து (Copy) ஒட்டவும் (Paste).
3. மேலே உள்ள 💾 **Save** பொத்தானை அழுத்தவும்.

#### படி 3: Web App-ஆக வெளியிடவும்
1. வலது மேல் மூலையில் உள்ள **Deploy** பொத்தானை அழுத்தி -> **New deployment** என்பதைத் தேர்ந்தெடுக்கவும்.
2. "Select type" அருகில் உள்ள கியர் ஐகானை அழுத்தி **Web app** என்பதைத் தேர்வு செய்யவும்.
3. கீழ்கண்டவாறு செட்டிங்ஸை மாற்றவும்:
   - **Execute as**: **Me (உங்கள் மின்னஞ்சல்)**
   - **Who has access**: **Anyone** *(மிகவும் முக்கியம்! அப்பொழுதுதான் 5 பேரும் பயன்படுத்த முடியும்).*
4. **Deploy** என்பதை அழுத்தவும். உங்கள் கூகுள் கணக்கு அனுமதி கேட்டால், **Authorize Access** கொடுத்து, **Advanced** கிளிக் செய்து, **Go to project (unsafe)** கொடுத்து, **Allow** செய்யவும்.
5. டிப்ளாய்மென்ட் முடிந்தவுடன், அங்கு வரும் **Web app URL**-ஐ காப்பி செய்து கொள்ளவும்.

#### படி 4: இணையதளத்துடன் இணைக்கவும்
1. உங்கள் [NutriTrack Pro Web Application](file:///d:/New%20folder/index.html)-ஐத் திறக்கவும்.
2. மேலே உள்ள **🔗 Cloud Database** பொத்தானை அழுத்தவும்.
3. நீங்கள் காப்பி செய்த Web App URL-ஐ அதில் ஒட்டி, **Connect & Sync** பொத்தானை அழுத்தவும்.
4. இந்த URL-ஐ உங்கள் மற்ற 4 நண்பர்களுக்கும் பகிரவும்!

---

### 💻 Google Apps Script Code (Copy & Paste)

```javascript
function doGet(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  // Headers check
  if (sheet.getLastRow() == 0) {
    sheet.appendRow(["id", "personName", "date", "breakfast", "lunch", "dinner", "snacks", "total", "notes"]);
  }
  
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var rows = [];
  
  for (var i = 1; i < data.length; i++) {
    var row = {};
    for (var j = 0; j < headers.length; j++) {
      row[headers[j]] = data[i][j];
    }
    rows.push(row);
  }
  
  return ContentService.createTextOutput(JSON.stringify(rows))
    .setMimeType(ContentService.MimeType.JSON)
    .setHeader("Access-Control-Allow-Origin", "*");
}

function doPost(e) {
  var responseHeaders = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "POST, GET, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type"
  };
  
  if (e.postData === undefined) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "No data found" }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
  }
  
  var params = JSON.parse(e.postData.contents);
  var action = params.action;
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  if (sheet.getLastRow() == 0) {
    sheet.appendRow(["id", "personName", "date", "breakfast", "lunch", "dinner", "snacks", "total", "notes"]);
  }
  
  var data = sheet.getDataRange().getValues();
  
  if (action === "save") {
    var item = params.data;
    var id = item.id;
    var rowIdx = -1;
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == id) {
        rowIdx = i + 1;
        break;
      }
    }
    
    var newRow = [
      item.id,
      item.personName,
      item.date,
      item.breakfast,
      item.lunch,
      item.dinner,
      item.snacks,
      item.total,
      item.notes || ""
    ];
    
    if (rowIdx !== -1) {
      sheet.getRange(rowIdx, 1, 1, 9).setValues([newRow]);
    } else {
      sheet.appendRow(newRow);
    }
    
    return ContentService.createTextOutput(JSON.stringify({ status: "success", message: "Saved successfully" }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
      
  } else if (action === "batch_save") {
    var items = params.data; // Array of items
    for (var k = 0; k < items.length; k++) {
      var item = items[k];
      var id = item.id;
      var rowIdx = -1;
      
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] == id) {
          rowIdx = i + 1;
          break;
        }
      }
      
      var newRow = [
        item.id,
        item.personName,
        item.date,
        item.breakfast,
        item.lunch,
        item.dinner,
        item.snacks,
        item.total,
        item.notes || ""
      ];
      
      if (rowIdx !== -1) {
        sheet.getRange(rowIdx, 1, 1, 9).setValues([newRow]);
      } else {
        sheet.appendRow(newRow);
        // Refresh local data array
        data.push(newRow);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "success", message: "Batch saved successfully" }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
      
  } else if (action === "delete") {
    var idToDelete = params.id;
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] == idToDelete) {
        sheet.deleteRow(i + 1);
        break;
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "success", message: "Deleted successfully" }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
      
  } else if (action === "clear_all") {
    sheet.clearContents();
    sheet.appendRow(["id", "personName", "date", "breakfast", "lunch", "dinner", "snacks", "total", "notes"]);
    return ContentService.createTextOutput(JSON.stringify({ status: "success", message: "Cleared successfully" }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader("Access-Control-Allow-Origin", "*");
  }
  
  return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Invalid action" }))
    .setMimeType(ContentService.MimeType.JSON)
    .setHeader("Access-Control-Allow-Origin", "*");
}

// Handle OPTIONS preflight requests
function doOptions(e) {
  return ContentService.createTextOutput("")
    .setMimeType(ContentService.MimeType.TEXT)
    .setHeader("Access-Control-Allow-Origin", "*")
    .setHeader("Access-Control-Allow-Methods", "POST, GET, OPTIONS")
    .setHeader("Access-Control-Allow-Headers", "Content-Type");
}
```
