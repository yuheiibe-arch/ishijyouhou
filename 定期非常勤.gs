// ==========================================
// 【定期非常勤】一括処理セット（ラッパー）
// ==========================================

function processPartTime_AllSteps(targetYear) {
  generatePartTimeMaster_Dynamic(targetYear);
  generatePartTimeAttendance_Dynamic(targetYear);
}

function generatePartTimeMaster_Dynamic(targetYear) {
  generateMaster_Core(targetYear, "定期非常勤");
}

function generatePartTimeAttendance_Dynamic(targetYear) {
  generateAttendance_Core(targetYear, "定期非常勤");
}

function appendPartTimeDoctor_Single(targetYear, headers, rowData, contractText, contractWithBreakText) {
  appendDoctor_Single_Core(targetYear, headers, rowData, "定期非常勤", contractText, contractWithBreakText);
}