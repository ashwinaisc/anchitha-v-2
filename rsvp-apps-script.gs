function doPost(event) {
  try {
    const { name, phone, count, version } = JSON.parse(event.postData.contents);
    const guestCount = Number(count);
    const invitationVersion = rsvpInvitationLabel(version);
    if (typeof name !== 'string' || !name.trim() || name.length > 160 ||
        typeof phone !== 'string' || !/^\+\d{7,15}$/.test(phone) ||
        !Number.isInteger(guestCount) || guestCount < 1 || guestCount > 20) {
      return rsvpResponse(false);
    }

    const sheet = rsvpSheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (sheet.getRange('E1').getValue() !== 'Invitation Version') formatRsvpSheet();
      sheet.appendRow([new Date(), "'" + name.trim(), "'" + phone, guestCount, invitationVersion]);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    return rsvpResponse(true);
  } catch {
    return rsvpResponse(false);
  }
}

function rsvpInvitationLabel(version) {
  if (version === "1") return "Anchitha's invitation";
  if (version === "2") return "Sibin's invitation";
  return 'Anchitha and Sibin';
}

function rsvpSheet() {
  // Set the destination spreadsheet ID in the deployed Apps Script project.
  return SpreadsheetApp.openById('YOUR_RSVP_SPREADSHEET_ID').getSheetById(0);
}

function formatRsvpSheet() {
  const sheet = rsvpSheet();
  sheet.getRange('A1:E1').setValues([['Timestamp', 'Name', 'Phone', 'Guests', 'Invitation Version']])
    .setBackground('#6b2037').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  sheet.getRange('A2:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  [170, 210, 150, 90, 185].forEach((width, index) => sheet.setColumnWidth(index + 1, width));
  const count = sheet.getLastRow() - 1;
  if (count > 0) {
    const versions = sheet.getRange(2, 5, count, 1);
    versions.getValues().forEach(([version], index) => {
      if (version === '') versions.getCell(index + 1, 1).setValue('Anchitha and Sibin');
    });
  }
}

function rsvpResponse(saved) {
  return ContentService.createTextOutput(JSON.stringify({ saved }))
    .setMimeType(ContentService.MimeType.JSON);
}
