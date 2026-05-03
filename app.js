function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const status    = e.parameter.status    || "";
  const duration  = parseInt(e.parameter.duration) || 0;
  const timestamp = e.parameter.timestamp || "";

  // ── Fetch the NEW parameters sent by the updated ESP32 ──────────────────────
  const pDate  = e.parameter.date  || "";
  const pStart = e.parameter.start || "";
  const pRun   = e.parameter.run   || "";
  const pStop  = e.parameter.stop  || "";

  // ── Parse timestamp for Summary math only ───────────────────────────────────
  // We still need the raw Date object to calculate the "Gap" between stops.
  const eventDt = new Date(timestamp.replace(/-/g, "/"));

  // ── Sheet 1: Generator Log ──────────────────────────────────────────────────
  const logSheet = ss.getSheetByName("Generator Log") || ss.insertSheet("Generator Log");

  if (logSheet.getLastRow() === 0) {
    logSheet.appendRow(["Date", "Start", "Running Time", "Stop", "States"]);
    logSheet.getRange("A1:E1").setFontWeight("bold").setBackground("#f3f3f3");
  }

  // Simply use the strings provided by the ESP32 URL
  if (status === "STARTED") {
    logSheet.appendRow([pDate, pStart, pRun, pStop, "ON"]);

  } else if (status === "RUNNING_LOG") {
    logSheet.appendRow([pDate, pStart, pRun, pStop, "ON"]);

  } else if (status === "STOPPED") {
    logSheet.appendRow([pDate, pStart, pRun, pStop, "OFF"]);

  } else if (status === "STOPPED_RECOVERED") {
    logSheet.appendRow([pDate, pStart, pRun, pStop, "OFF (recovered)"]);

  } else if (status === "DAILY_PING") {
    const pingState = duration === 1 ? "ON" : "OFF";
    logSheet.appendRow([pDate, "-", "-", "-", "DAILY_PING: " + pingState]);
  }
  
  // (Optional: You can comment this out if the sheet gets slow over time)
  logSheet.autoResizeColumns(1, 5);

  // ── Sheet 2: Summary (STOPPED events only) ──────────────────────────────────
  if (status === "STOPPED" || status === "STOPPED_RECOVERED") {
    const sumSheet = ss.getSheetByName("Summary") || ss.insertSheet("Summary");

    if (sumSheet.getLastRow() === 0) {
      sumSheet.appendRow(["Date", "Start", "Stop", "Duration (hh:mm)", "Gap (hh:mm)", "HiddenTimestamp"]);
      sumSheet.getRange("A1:F1").setFontWeight("bold").setBackground("#f3f3f3");
      sumSheet.hideColumns(6);
    }

    // Format Duration for BOTH standard stops and recovered stops
    const durH = Math.floor(duration / 3600);
    const durM = Math.floor((duration % 3600) / 60);
    const formattedDuration = durH + ":" + (durM < 10 ? "0"+durM : durM);

    // Calculate Gap from last stop
    let gapStr = "-";
    const lastRowSum = sumSheet.getLastRow();
    if (lastRowSum > 1) {
      const lastStopMs = sumSheet.getRange(lastRowSum, 6).getValue();
      if (lastStopMs) {
        // Reconstruct the true start time using the event timestamp and duration
        const currentStartMs = eventDt.getTime() - (duration * 1000);
        const gapSec = Math.floor((currentStartMs - lastStopMs) / 1000);
        
        if (gapSec > 0) {
          const gapH = Math.floor(gapSec / 3600);
          const gapM = Math.floor((gapSec % 3600) / 60);
          gapStr = gapH + ":" + (gapM < 10 ? "0"+gapM : gapM);
        }
      }
    }

    sumSheet.appendRow([pDate, pStart, pStop, formattedDuration, gapStr, eventDt.getTime()]);
  }

  return ContentService.createTextOutput("OK");
}

