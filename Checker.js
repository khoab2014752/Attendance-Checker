function checkAttendanceChange(e) {
  // --- CONFIGURATION ---
  const myEmail = "yourname"; // <--- Put your email here
  const targetTabName = "yourtab"; 
  const myFinalName = ""; 
  
  // Map Rows to Time Slots
  const timeMap = {
    4: "08:00",
    5: "09:00",
    6: "10:00",
    7: "11:00",
    8: "14:00",
    9: "15:00",
    10: "16:00",
    11: "17:00",
    12: "18:00",
    13: "19:00",
    14: "20:00",
    15: "21:00"
  };
  // ---------------------

  if (!e || !e.range) return;

  const sheet = e.source.getActiveSheet();
  if (sheet.getName() !== targetTabName) return;

  const newValue = e.range.getValue();
  const cleanValue = String(newValue).trim();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  // 1. Check if the value is "Anh Khoax"
  if (cleanValue === myFinalName) {
    
    // 2. Get the TIME (from the Row Map)
    const timeSlot = timeMap[row] || "Unknown Time";

    // 3. Get the DATE (Smart Merge Detection)
    // We look at Row 2 in the same column
    const headerCell = sheet.getRange(2, col);
    let dateLabel = headerCell.getValue();

    // If the cell is empty, it's likely part of a merged header (e.g., DO2:DZ2).
    // We ask the sheet: "What is the merged block here?" and get the value of that block.
    if (headerCell.isPartOfMerge()) {
      dateLabel = headerCell.getMergedRanges()[0].getValue();
    }
    
    // Clean up the date (in case it's a raw Date object)
    // If it's a date object, we format it. If it's text (like "01/02"), we keep it.
    if (dateLabel instanceof Date) {
      dateLabel = Utilities.formatDate(dateLabel, Session.getScriptTimeZone(), "dd/MM");
    }

    try {
      MailApp.sendEmail({
        to: myEmail,
        subject: `✅ Attendance: ${dateLabel} @ ${timeSlot}`,
        body: `
          New attendance marked!
          
          📅 Date:   ${dateLabel}
          ⏰ Time:   ${timeSlot}
          📝 Status: ${cleanValue}
          
          (Column: ${col}, Row: ${row})
          Link: ${e.source.getUrl()}
        `
      });
      console.log(`Email sent: ${dateLabel} @ ${timeSlot}`);
    } catch (err) {
      console.log("Failed: " + err);
    }
  }
}
