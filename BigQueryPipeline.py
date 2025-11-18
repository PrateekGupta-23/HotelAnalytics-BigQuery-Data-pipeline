function mergeReviewsAndFeedback() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reviewsSheet = ss.getSheetByName("Reviews");
  const feedbackSheet = ss.getSheetByName("Bad Feedback");
 
  if (!reviewsSheet || !feedbackSheet) {
    Browser.msgBox("Error: One or more sheets are missing! Check sheet names.");
    return;
  }
 
  const reviewsData = reviewsSheet.getDataRange().getValues();
  const feedbackData = feedbackSheet.getDataRange().getValues();
 
  const reviewsHeaders = reviewsData[0];
  const feedbackHeaders = feedbackData[0];
 
  const dateIndex = reviewsHeaders.indexOf("Date");
  const scoreIndex = reviewsHeaders.indexOf("Score");
 
  const captureDateIndex = feedbackHeaders.indexOf("Capture Date");
  const remarksIndex = feedbackHeaders.indexOf("Remarks");
 
  if (dateIndex === -1 || captureDateIndex === -1 || scoreIndex === -1 || remarksIndex === -1) {
    Browser.msgBox("Error: One or more key columns are missing! Check column names.");
    return;
  }
 
  // Utility to format date into "yyyy-MM-dd"
  function formatDate(date) {
    if (date instanceof Date) {
      return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
    }
    let parsed = new Date(date);
    if (!isNaN(parsed)) {
      return Utilities.formatDate(parsed, Session.getScriptTimeZone(), "yyyy-MM-dd");
    }
    return date.toString().trim();
  }
 
  const scoreMap = {};
  const remarkMap = {};
 
  // Map: date → array of scores
  for (let i = 1; i < reviewsData.length; i++) {
    const rawDate = reviewsData[i][dateIndex];
    const score = reviewsData[i][scoreIndex];
    if (rawDate) {
      const date = formatDate(rawDate);
      if (!scoreMap[date]) scoreMap[date] = [];
      scoreMap[date].push(score);
    }
  }
 
  // Map: date → array of remarks
  for (let i = 1; i < feedbackData.length; i++) {
    const rawDate = feedbackData[i][captureDateIndex];
    const remark = feedbackData[i][remarksIndex];
    if (rawDate) {
      const date = formatDate(rawDate);
      if (!remarkMap[date]) remarkMap[date] = [];
      remarkMap[date].push(remark);
    }
  }
 
  // Get all unique dates
  const allDates = Array.from(new Set([...Object.keys(scoreMap), ...Object.keys(remarkMap)]));
 
  const merged = [["Date", "Score", "Remarks"]];
 
  allDates.forEach(date => {
    const scores = scoreMap[date] || [];
    const remarks = remarkMap[date] || [];
 
    const maxLen = Math.max(scores.length, remarks.length, 1);
 
    for (let i = 0; i < maxLen; i++) {
      merged.push([
        date,
        scores[i] !== undefined ? scores[i] : "",
        remarks[i] !== undefined ? remarks[i] : ""
      ]);
    }
  });
 
  // Write output
  const outputSheet = ss.getSheetByName("Reviews_Feedback_Merged") || ss.insertSheet("Reviews_Feedback_Merged");
  outputSheet.clear();
  outputSheet.getRange(1, 1, merged.length, merged[0].length).setValues(merged);
}
 
 