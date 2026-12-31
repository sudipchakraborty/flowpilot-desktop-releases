/**
 * Registers a download in the bound Google Sheet and emails the installer link.
 * Runs in the publisher's Google account. See SETUP.md.
 */
const DOWNLOAD = "https://github.com/sudipchakraborty/flowpilot-desktop-releases/releases/latest/download/FlowPilot-Setup.msi";
const NOTES = "https://github.com/sudipchakraborty/flowpilot-desktop-releases/releases/latest";
const EMAILS_PER_ADDRESS = 3;  // In 24 hours. Stops the form from being used to flood someone's inbox.
const EMAILS_PER_DAY = 80;     // In 24 hours. A free Google account can email 100 recipients a day.
const DAY = 24 * 60 * 60 * 1000;

function doPost(event) {
  const fields = (event && event.parameter) || {};
  let result;
  try {
    result = register(fields);
  } catch (error) {
    console.error(error);
    result = { ok: false, message: "Could not send the email. Please try again later." };
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function register(fields) {
  const sent = { ok: true, message: "Check your email for the download link. It can take a few minutes. Look in spam too." };
  if (fields.website) return sent;  // Only bots fill in the hidden field.
  const name = String(fields.name || "").trim().slice(0, 100);
  const email = String(fields.email || "").trim().toLowerCase();
  if (!name) return { ok: false, message: "Enter your name." };
  if (email.length > 254 || !/^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/.test(email)) {
    return { ok: false, message: "Enter a valid email address." };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) sheet.appendRow(["Registered", "Name", "Email"]);
    const since = Date.now() - DAY;
    const recent = sheet.getDataRange().getValues().slice(1)
      .filter(row => row[0] instanceof Date && row[0].getTime() > since);
    if (recent.filter(row => String(row[2]).replace(/^'/, "") === email).length >= EMAILS_PER_ADDRESS) {
      return { ok: false, message: "The link was already sent to this address. Check your spam folder or try again tomorrow." };
    }
    if (recent.length >= EMAILS_PER_DAY || MailApp.getRemainingDailyQuota() < 1) {
      return { ok: false, message: "Today's registration limit has been reached. Please try again tomorrow." };
    }
    sheet.appendRow([new Date(), plain(name), plain(email)]);
    SpreadsheetApp.flush();
    sendLink(email);
  } finally {
    lock.releaseLock();
  }
  return sent;
}

/** Keep submitted text from running as a spreadsheet formula. */
function plain(text) {
  return /^[=+\-@\t\r]/.test(text) ? "'" + text : text;
}

/** The email never repeats submitted text, so strangers cannot use it to send their own message. */
function sendLink(email) {
  MailApp.sendEmail({
    to: email,
    name: "FlowPilot",
    subject: "Your FlowPilot download link",
    body: "Thank you for registering.\n\nDownload FlowPilot for Windows:\n" + DOWNLOAD +
      "\n\nThe link always downloads the latest version. Open FlowPilot-Setup.msi to install it. " +
      "Windows may show \"Unknown publisher\".\n\nWhat's new:\n" + NOTES +
      "\n\nIf you did not register, ignore this email.",
    htmlBody: '<p>Thank you for registering.</p><p><a href="' + DOWNLOAD + '"><b>Download FlowPilot</b></a></p>' +
      "<p>The link always downloads the latest version. Open <b>FlowPilot-Setup.msi</b> to install it. " +
      'Windows may show "Unknown publisher".</p><p><a href="' + NOTES + '">What\'s new</a></p>' +
      "<p>If you did not register, ignore this email.</p>",
  });
}
