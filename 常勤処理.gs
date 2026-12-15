// ==========================================
// 【常勤】一括処理セット（ラッパー）
// ==========================================

function processFullTime_AllSteps(targetYear) {
  generateFullTimeMaster_Dynamic(targetYear);
  generateFullTimeAttendance_Dynamic(targetYear);
}

function generateFullTimeMaster_Dynamic(targetYear) {
  generateMaster_Core(targetYear, "常勤");
}

function generateFullTimeAttendance_Dynamic(targetYear) {
  generateAttendance_Core(targetYear, "常勤");
}

function appendFullTimeDoctor_Single(targetYear, headers, rowData, contractText, contractWithBreakText) {
  appendDoctor_Single_Core(targetYear, headers, rowData, "常勤", contractText, contractWithBreakText);
}