let sheetID = "18n-ZZEJT9GB9cxrI3MSmfV_Wir67W-qSckF5PGUhQfI";
let formID = "1O2LvcFRrBTzcVYRtMs3prjG_pQzob5iaeUyDbZNwXJg";
let ss = SpreadsheetApp.openById(sheetID);
let sendDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy");
let form = FormApp.openById(formID);
let formItems = form.getItems();
let stafflistItemId = 1523854334;
let transTypeId = 1394313443;
let dateId = 992133057;
let startTimeId = 1844059324;
let endTimeId = 1349387509;
let timeUsedID = 454415261;
let noteID = 1497802318;

// Deletes existing onFormSubmit and populateStaffdropdown triggers to avoid duplicate runs
function installTriggers() {
  const handlers = ["onFormSubmit", "populateStaffdropdown"];
  ScriptApp.getProjectTriggers()
    .filter(t => handlers.includes(t.getHandlerFunction()))
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger("onFormSubmit")
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();

  ScriptApp.newTrigger("populateStaffdropdown")
    .forSpreadsheet(ss)
    .onOpen()
    .create();
}

function timebackStaffList() {
  let hasResponses = form.getResponses().length > 0;
  let staffSheet = ss.getSheetByName("Staff_List");
  let staffrange = staffSheet.getRange(2, 1, staffSheet.getLastRow() - 1, 2).getValues();
  let stafflist = [];

  for (let i = 0; i < staffrange.length; i++) {
    if (staffrange[i][0] !== "") {
      if (!hasResponses) {
        stafflist.push(staffrange[i][0]);
      } else if (staffrange[i][1] !== 0 && staffrange[i][1] !== "") {
        stafflist.push(staffrange[i][0] + " Balance: " + staffrange[i][1] + " hour(s)");
      }
    }
  }
  return stafflist;
}

function populateStaffdropdown() {
  let stafflist = timebackStaffList();
  if (stafflist.length == 0) {
    stafflist = ["No outstanding time back arrangements"];
  }
  form.getItemById(stafflistItemId).asListItem().setChoiceValues(stafflist);
}

function getAnswer(response, itemId) {
  let itemResponse = response.getResponseForItem(form.getItemById(itemId));
  return itemResponse ? itemResponse.getResponse() : "";
}

function onFormSubmit(e) {
  let responses = form.getResponses();
  let lastresponse = responses[responses.length - 1];
  let formData = {
    name: getAnswer(lastresponse, stafflistItemId),
    transtype: getAnswer(lastresponse, transTypeId),
    date_: getAnswer(lastresponse, dateId),
    startTime: getAnswer(lastresponse, startTimeId),
    endTime: getAnswer(lastresponse, endTimeId),
    timeUsed: getAnswer(lastresponse, timeUsedID),
    notes: getAnswer(lastresponse, noteID)
  };
  sendUpdatetoManagers(formData);
  SpreadsheetApp.flush();
  populateStaffdropdown();
}

function getFormValues() {
  formItems.forEach((item) => {
    let id = item.getId();
    let title = item.getTitle();
    let type = item.getType();
    Logger.log("type: " + type + " id: " + id + " title: " + title);
  });
}

function sendUpdatetoManagers(formData) {
  let managerSheet = ss.getSheetByName("MailingList");
  let managerRange = managerSheet.getRange(2, 1, managerSheet.getLastRow() - 1, managerSheet.getLastColumn()).getValues();
  let calcTime;

  if (formData.transtype === "Used") {
    calcTime = `${formData.timeUsed} hour(s)`;
  } else {
    let [startH, startM] = formData.startTime.split(":").map(Number);
    let [endH, endM] = formData.endTime.split(":").map(Number);
    let totalMins = (endH * 60 + endM) - (startH * 60 + startM);
    let hours = Math.round((totalMins / 60) * 100) / 100;
    calcTime = `${hours} hour(s) (${formData.startTime} - ${formData.endTime})`;
  }

  for (let i = 0; i < managerRange.length; i++) {
    let firstName = managerRange[i][0];
    let lastName = managerRange[i][1];
    let email_ = managerRange[i][2];
    let status = managerRange[i][3];

    if (status == true) {
      GmailApp.sendEmail(
        email_,
        `Time ${formData.transtype} for ${formData.name} ,${formData.date_}-${sendDate}`,
        `This message is to confirm Time ${formData.transtype} for ${formData.name}.\n${calcTime}\nEarned on/Used on ${formData.date_}`
      );
    }
  }
}
