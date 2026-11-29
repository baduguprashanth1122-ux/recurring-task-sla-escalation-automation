// Replace with your email address to receive Manager & Leadership test alerts
const TEST_EMAIL = "your email";

function setupAssignmentSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.rename("Allo Innoware - Recurring Task & Escalation System");

  const today = new Date();
  const formatDate = (d) => Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
  const todayStr = formatDate(today);

  // Helper to create or clear a sheet
  function getOrCreateSheet(name) {
    let sheet = ss.getSheetByName(name);
    if (sheet) {
      sheet.clear();
    } else {
      sheet = ss.insertSheet(name);
    }
    return sheet;
  }

  // Helper to style headers
  function styleHeader(sheet, numCols, colorHex) {
    const headerRange = sheet.getRange(1, 1, 1, numCols);
    headerRange
      .setBackground(colorHex)
      .setFontColor("#FFFFFF")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, numCols);
  }

  // ==========================================
  // 1. TASK_MASTER TAB
  // ==========================================
  const masterSheet = getOrCreateSheet("Task_Master");
  const masterHeaders = [
    "Task_ID", "Task_Name", "Assigned_To", "Employee_Email",
    "Frequency_Days", "Proof_Type", "Manager_Email", "Leadership_Email", "Active"
  ];
  const masterData = [
    ["T01", "Daily Operations Update", "Employee A", TEST_EMAIL, 1, "WhatsApp Update", TEST_EMAIL, TEST_EMAIL, "Yes"],
    ["T02", "Portal Task A", "Employee B", TEST_EMAIL, 7, "Ticket ID", TEST_EMAIL, TEST_EMAIL, "Yes"],
    ["T03", "Portal Task B", "Employee C", TEST_EMAIL, 15, "Ticket ID", TEST_EMAIL, TEST_EMAIL, "Yes"],
    ["T04", "Portal Task C", "Employee D", TEST_EMAIL, 30, "Ticket ID", TEST_EMAIL, TEST_EMAIL, "Yes"]
  ];
  masterSheet.getRange(1, 1, 1, masterHeaders.length).setValues([masterHeaders]);
  masterSheet.getRange(2, 1, masterData.length, masterHeaders.length).setValues(masterData);
  styleHeader(masterSheet, masterHeaders.length, "#1F4E78");

  // ==========================================
  // 2. EMPLOYEE_WORKSPACE TAB (Single-Point View)
  // ==========================================
  const empSheet = getOrCreateSheet("Employee_Workspace");
  const empHeaders = [
    "Cycle_ID", "Task_ID", "Task_Name", "Assigned_To",
    "Due_Date", "Status", "Proof_Required", "Ticket_ID / Proof_Note", "Mark_Complete"
  ];
  const empData = [
    [`T01-${todayStr}`, "T01", "Daily Operations Update", "Employee A", todayStr, "Pending", "WhatsApp Update (e.g., Posted at 10:30 AM)", "", false],
    [`T02-${todayStr}`, "T02", "Portal Task A", "Employee B", todayStr, "Pending", "Ticket ID", "", false],
    [`T03-${todayStr}`, "T03", "Portal Task B", "Employee C", todayStr, "Pending", "Ticket ID", "", false],
    [`T04-${todayStr}`, "T04", "Portal Task C", "Employee D", todayStr, "Pending", "Ticket ID", "", false]
  ];
  empSheet.getRange(1, 1, 1, empHeaders.length).setValues([empHeaders]);
  empSheet.getRange(2, 1, empData.length, empHeaders.length).setValues(empData);
  empSheet.getRange(2, 9, empData.length, 1).insertCheckboxes();
  styleHeader(empSheet, empHeaders.length, "#2E7D32");

  // ==========================================
  // 3. COMPLETION_LOG TAB (Audit Trail)
  // ==========================================
  const logSheet = getOrCreateSheet("Completion_Log");
  const logHeaders = [
    "Cycle_ID", "Task_ID", "Task_Name", "Completed_By",
    "Due_Date", "Completed_Timestamp", "Ticket_ID / Proof_Note", "On_Time?"
  ];
  logSheet.getRange(1, 1, 1, logHeaders.length).setValues([logHeaders]);
  styleHeader(logSheet, logHeaders.length, "#455A64");

  // ==========================================
  // 4. MANAGER_DASHBOARD TAB (Alerts & Escalations)
  // ==========================================
  const mgrSheet = getOrCreateSheet("Manager_Dashboard");
  const mgrHeaders = [
    "Cycle_ID", "Task_ID", "Task_Name", "Assigned_To", "Due_Date",
    "Status", "Manager_Alert_Sent", "Manager_Acknowledged", "Ack_Timestamp", "Leadership_Escalated"
  ];
  const mgrData = [
    [`T01-${todayStr}`, "T01", "Daily Operations Update", "Employee A", todayStr, "Pending", "", false, "", ""],
    [`T02-${todayStr}`, "T02", "Portal Task A", "Employee B", todayStr, "Pending", "", false, "", ""],
    [`T03-${todayStr}`, "T03", "Portal Task B", "Employee C", todayStr, "Pending", "", false, "", ""],
    [`T04-${todayStr}`, "T04", "Portal Task C", "Employee D", todayStr, "Pending", "", false, "", ""]
  ];
  mgrSheet.getRange(1, 1, 1, mgrHeaders.length).setValues([mgrHeaders]);
  mgrSheet.getRange(2, 1, mgrData.length, mgrHeaders.length).setValues(mgrData);
  mgrSheet.getRange(2, 8, mgrData.length, 1).insertCheckboxes();
  styleHeader(mgrSheet, mgrHeaders.length, "#B71C1C");

  // ==========================================
  // 5. SLA_&_TEST_GUIDE TAB
  // ==========================================
  const guideSheet = getOrCreateSheet("SLA_&_Test_Guide");
  const guideHeaders = ["Section", "Details / Configuration"];
  const guideData = [
    ["Daily Task Completion Method", "Employee posts update in WhatsApp group, enters a short confirmation note (e.g., 'Posted in WA at 10:15 AM') in Employee_Workspace, and checks Mark_Complete. Apps Script auto-captures user email and exact timestamp."],
    ["Same-Day Manager Alert SLA", "Trigger runs at 4:00 PM IST. Any task due today (or overdue) still marked 'Pending' with Manager_Alert_Sent = blank triggers 1 email to the Manager and stamps 'YES - [Timestamp]'."],
    ["Manager Acknowledgement", "Manager reviews the alert and checks 'Manager_Acknowledged' in Manager_Dashboard. Script auto-stamps Ack_Timestamp."],
    ["Leadership Escalation SLA", "Trigger runs at 6:00 PM IST. If a task is still Pending AND (Manager did not acknowledge OR task remains unresolved past grace window), script emails Leadership and stamps 'YES - [Timestamp]'."],
    ["Zero Duplicate Protection", "Every cycle has a unique Cycle_ID (TaskID + DueDate). Scripts check Cycle_ID and Alert/Escalation flags before creating rows or sending emails."]
  ];
  guideSheet.getRange(1, 1, 1, guideHeaders.length).setValues([guideHeaders]);
  guideSheet.getRange(2, 1, guideData.length, guideHeaders.length).setValues(guideData);
  guideSheet.setColumnWidth(1, 240);
  guideSheet.setColumnWidth(2, 750);
  guideSheet.getRange(2, 1, guideData.length, 2).setWrap(true);
  styleHeader(guideSheet, guideHeaders.length, "#4A148C");

  // Delete default Sheet1 if it exists
  const defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet) {
    ss.deleteSheet(defaultSheet);
  }
/ ==========================================
// 1. CUSTOM MENU FOR EASY TESTING & TRIGGERS
// ==========================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Allo Task Automation")
    .addItem("Run Manager Alert Check (4:00 PM SLA)", "runManagerAlerts")
    .addItem("Run Leadership Escalation Check (6:00 PM SLA)", "runLeadershipEscalations")
    .addSeparator()
    .addItem("Install Automatic Daily Triggers (4 PM & 6 PM)", "installDailyTriggers")
    .addToUi();
}

// ==========================================
// 2. REAL-TIME COMPLETION & ACKNOWLEDGEMENT
// ==========================================
function onEdit(e) {
  if (!e) return;
  const sheet = e.source.getActiveSheet();
  const sheetName = sheet.getName();
  const range = e.range;
  const row = range.getRow();
  const col = range.getColumn();

  if (row < 2) return; // Ignore header row

  // --- A. EMPLOYEE WORKSPACE: MARK COMPLETE (Col 9) ---
  if (sheetName === "Employee_Workspace" && col === 9 && e.value === "TRUE") {
    handleTaskCompletion(e.source, sheet, row);
  }

  // --- B. MANAGER DASHBOARD: ACKNOWLEDGED (Col 8) ---
  if (sheetName === "Manager_Dashboard" && col === 8) {
    const tz = Session.getScriptTimeZone();
    if (e.value === "TRUE") {
      const nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");
      sheet.getRange(row, 9).setValue(nowStr);
    } else {
      sheet.getRange(row, 9).setValue("");
    }
  }
}

function handleTaskCompletion(ss, empSheet, row) {
  const rowData = empSheet.getRange(row, 1, 1, 9).getValues()[0];
  const [cycleId, taskId, taskName, assignedTo, dueDateVal, status, proofReq, proofNote] = rowData;

  // Validate proof/Ticket ID is entered
  if (!proofNote || String(proofNote).trim() === "") {
    empSheet.getRange(row, 9).setValue(false);
    ss.toast("Please enter a Ticket ID or WhatsApp confirmation note before marking complete.", "Proof Required", 5);
    return;
  }

  const logSheet = ss.getSheetByName("Completion_Log");
  const masterSheet = ss.getSheetByName("Task_Master");
  const mgrSheet = ss.getSheetByName("Manager_Dashboard");
  const tz = Session.getScriptTimeZone();

  // Duplicate check in Completion_Log (Test 8)
  const existingLogs = logSheet.getLastRow() > 1
    ? logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 1).getValues().flat()
    : [];
  if (existingLogs.includes(cycleId)) {
    ss.toast(`Cycle ${cycleId} is already logged.`, "Duplicate Prevented", 4);
    empSheet.getRange(row, 9).setValue(false);
    return;
  }

  // Calculate timestamps and On-Time status
  const now = new Date();
  const nowStr = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");
  const dueDate = new Date(dueDateVal);
  const dueDateStr = Utilities.formatDate(dueDate, tz, "yyyy-MM-dd");
  const todayStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");
  const onTime = todayStr <= dueDateStr ? "Yes" : "No";
  const userEmail = Session.getActiveUser().getEmail() || assignedTo;

  // 1. Append to Completion_Log
  logSheet.appendRow([
    cycleId, taskId, taskName, `${assignedTo} (${userEmail})`,
    dueDateStr, nowStr, proofNote, onTime
  ]);

  // 2. Lookup Frequency_Days from Task_Master
  const masterData = masterSheet.getDataRange().getValues();
  let freqDays = 1;
  for (let i = 1; i < masterData.length; i++) {
    if (masterData[i][0] === taskId) {
      freqDays = Number(masterData[i][4]) || 1;
      break;
    }
  }

  // 3. Calculate Next Cycle Due Date
  const nextDue = new Date(dueDate);
  nextDue.setDate(nextDue.getDate() + freqDays);
  const nextDueStr = Utilities.formatDate(nextDue, tz, "yyyy-MM-dd");
  const nextCycleId = `${taskId}-${nextDueStr}`;

  // 4. Advance Employee_Workspace row to next cycle
  empSheet.getRange(row, 1).setValue(nextCycleId);
  empSheet.getRange(row, 5).setValue(nextDueStr);
  empSheet.getRange(row, 6).setValue("Pending");
  empSheet.getRange(row, 8).setValue("");
  empSheet.getRange(row, 9).setValue(false);

  // 5. Sync Manager_Dashboard row to next cycle
  const mgrData = mgrSheet.getDataRange().getValues();
  for (let i = 1; i < mgrData.length; i++) {
    if (mgrData[i][1] === taskId) {
      const mRow = i + 1;
      mgrSheet.getRange(mRow, 1).setValue(nextCycleId);
      mgrSheet.getRange(mRow, 5).setValue(nextDueStr);
      mgrSheet.getRange(mRow, 6).setValue("Pending");
      mgrSheet.getRange(mRow, 7).setValue("");    // Clear Manager_Alert_Sent
      mgrSheet.getRange(mRow, 8).setValue(false); // Reset Manager_Acknowledged
      mgrSheet.getRange(mRow, 9).setValue("");    // Clear Ack_Timestamp
      mgrSheet.getRange(mRow, 10).setValue("");   // Clear Leadership_Escalated
      break;
    }
  }

  ss.toast(`Logged ${cycleId}. Next cycle due: ${nextDueStr}`, "Task Completed!", 5);
}

// ==========================================
// 3. SAME-DAY MANAGER ALERT (4:00 PM SLA)
// ==========================================
function runManagerAlerts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mgrSheet = ss.getSheetByName("Manager_Dashboard");
  const masterSheet = ss.getSheetByName("Task_Master");
  const tz = Session.getScriptTimeZone();

  const todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");

  // Map Task_ID -> Manager_Email
  const masterData = masterSheet.getDataRange().getValues();
  const managerEmails = {};
  for (let i = 1; i < masterData.length; i++) {
    managerEmails[masterData[i][0]] = masterData[i][6];
  }

  const mgrData = mgrSheet.getDataRange().getValues();
  let alertsSent = 0;

  for (let i = 1; i < mgrData.length; i++) {
    const [cycleId, taskId, taskName, assignedTo, dueDateVal, status, alertSent] = mgrData[i];
    const dueDateStr = Utilities.formatDate(new Date(dueDateVal), tz, "yyyy-MM-dd");

    // Trigger only if Pending, due today/overdue, and NOT already alerted
    if (status === "Pending" && dueDateStr <= todayStr && !alertSent) {
      const recipient = managerEmails[taskId];
      if (recipient) {
        const subject = `[Action Required] Pending Task Alert: ${taskName} (${assignedTo})`;
        const body = `Hello Manager,\n\n` +
          `The following recurring task is still pending as of the 4:00 PM SLA cutoff:\n\n` +
          `- Task: ${taskName} (${taskId})\n` +
          `- Cycle ID: ${cycleId}\n` +
          `- Assigned To: ${assignedTo}\n` +
          `- Due Date: ${dueDateStr}\n\n` +
          `Please follow up with the employee and check 'Manager_Acknowledged' in the Manager_Dashboard tab.\n` +
          `Sheet Link: ${ss.getUrl()}`;

        MailApp.sendEmail(recipient, subject, body);
        mgrSheet.getRange(i + 1, 7).setValue(`YES - ${nowStr}`);
        alertsSent++;
      }
    }
  }

  ss.toast(`Manager Alert check complete. Emails sent: ${alertsSent}`, "SLA Check", 5);
}

// ==========================================
// 4. LEADERSHIP ESCALATION (6:00 PM SLA)
// ==========================================
function runLeadershipEscalations() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mgrSheet = ss.getSheetByName("Manager_Dashboard");
  const masterSheet = ss.getSheetByName("Task_Master");
  const tz = Session.getScriptTimeZone();

  const todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");

  // Map Task_ID -> Leadership_Email
  const masterData = masterSheet.getDataRange().getValues();
  const leadershipEmails = {};
  for (let i = 1; i < masterData.length; i++) {
    leadershipEmails[masterData[i][0]] = masterData[i][7];
  }

  const mgrData = mgrSheet.getDataRange().getValues();
  let escalationsSent = 0;

  for (let i = 1; i < mgrData.length; i++) {
    const [cycleId, taskId, taskName, assignedTo, dueDateVal, status, alertSent, mgrAck, ackTime, escalated] = mgrData[i];
    const dueDateStr = Utilities.formatDate(new Date(dueDateVal), tz, "yyyy-MM-dd");

    // Escalate if still Pending, due today/overdue, Manager was already alerted, and NOT yet escalated
    if (status === "Pending" && dueDateStr <= todayStr && alertSent && !escalated) {
      const recipient = leadershipEmails[taskId];
      if (recipient) {
        const ackStatus = mgrAck ? `Yes (at ${ackTime})` : "NO — Manager has not acknowledged";
        const subject = `[ESCALATION] Unresolved Recurring Task: ${taskName} (${assignedTo})`;
        const body = `Hello Leadership Team,\n\n` +
          `The following recurring task remains unresolved past the 6:00 PM escalation cutoff:\n\n` +
          `- Task: ${taskName} (${taskId})\n` +
          `- Cycle ID: ${cycleId}\n` +
          `- Assigned To: ${assignedTo}\n` +
          `- Due Date: ${dueDateStr}\n` +
          `- Manager Alert Sent: ${alertSent}\n` +
          `- Manager Acknowledged: ${ackStatus}\n\n` +
          `Please review in the Manager_Dashboard tab:\n${ss.getUrl()}`;

        MailApp.sendEmail(recipient, subject, body);
        mgrSheet.getRange(i + 1, 10).setValue(`YES - ${nowStr}`);
        escalationsSent++;
      }
    }
  }

  ss.toast(`Leadership Escalation check complete. Emails sent: ${escalationsSent}`, "Escalation Check", 5);
}

// ==========================================
// 5. ONE-CLICK AUTOMATIC TRIGGER INSTALLER
// ==========================================
function installDailyTriggers() {
  // Remove old triggers to avoid duplicates
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => ScriptApp.deleteTrigger(t));

  // 4:00 PM IST Manager Alert Trigger
  ScriptApp.newTrigger("runManagerAlerts")
    .timeBased()
    .everyDays(1)
    .atHour(16)
    .create();

  // 6:00 PM IST Leadership Escalation Trigger
  ScriptApp.newTrigger("runLeadershipEscalations")
    .timeBased()
    .everyDays(1)
    .atHour(18)
    .create();

  SpreadsheetApp.getUi().alert("Automatic daily triggers installed for 4:00 PM (Manager Alerts) and 6:00 PM (Leadership Escalations)!");
}

  SpreadsheetApp.getUi().alert("Setup Complete! All 5 tabs have been created.");
}
