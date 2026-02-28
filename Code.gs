const SPREADSHEET_ID = '1d6w0PK6z7FCqbqoSgQdhqzJ0HomV-AqIa32Dwa_jwx0';

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    let result;

    if (action === 'createSelfEvaluation') {
      result = createSelfEvaluation(data.payload);
    } else if (action === 'submitCommitteeScores') {
      result = submitCommitteeScores(data.payload);
    }

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ error: error.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    const action = e.parameter.action;
    let result;

    if (action === 'getEmployees') {
      result = getEmployees();
    } else if (action === 'getPendingEvaluations') {
      result = getPendingEvaluations();
    } else if (action === 'getEvaluation') {
      result = getEvaluation(e.parameter.id);
    } else if (action === 'getDashboardData') {
      result = getDashboardData(e.parameter.fiscalYear);
    } else {
      result = { message: 'Hello from Apps Script' };
    }

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ error: error.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getSheetData(sheetName) {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length === 0) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((header, i) => {
      obj[header] = row[i];
    });
    return obj;
  });
}

function getEmployees() {
  const employees = getSheetData('employees');
  return employees.filter(emp => emp.status === 'ACTIVE');
}

function createSelfEvaluation(payload) {
  const { employee_id, fiscal_year, round, leave_records, self_scores } = payload;
  
  const masterSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('evaluations_master');
  const masterData = masterSheet.getDataRange().getValues();
  const headers = masterData[0];
  
  // Check duplicate
  const empIdx = headers.indexOf('employee_id');
  const yearIdx = headers.indexOf('fiscal_year');
  const roundIdx = headers.indexOf('round');
  
  for (let i = 1; i < masterData.length; i++) {
    if (masterData[i][empIdx] === employee_id && 
        masterData[i][yearIdx] == fiscal_year && 
        masterData[i][roundIdx] === round) {
      throw new Error('มีการประเมินในรอบนี้แล้ว');
    }
  }

  const evaluation_id = 'EVAL-' + new Date().getTime();
  
  masterSheet.appendRow([
    evaluation_id, employee_id, fiscal_year, round, 'SELF_SUBMITTED', 0, '', ''
  ]);

  const leaveSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('leave_records');
  leaveSheet.appendRow([
    evaluation_id, 
    leave_records.late_times || 0, leave_records.late_days || 0,
    leave_records.sick_times || 0, leave_records.sick_days || 0,
    leave_records.personal_times || 0, leave_records.personal_days || 0,
    leave_records.other_times || 0, leave_records.other_days || 0
  ]);

  const scoreSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('evaluation_scores');
  self_scores.forEach((score, index) => {
    scoreSheet.appendRow([
      evaluation_id, 'SELF', 'SELF', index + 1, score
    ]);
  });

  return { success: true, evaluation_id };
}

function getPendingEvaluations() {
  const master = getSheetData('evaluations_master');
  const employees = getSheetData('employees');
  
  const pending = master.filter(e => e.status === 'SELF_SUBMITTED' || e.status === 'UNDER_REVIEW');
  
  return pending.map(e => {
    const emp = employees.find(emp => emp.employee_id === e.employee_id);
    return {
      ...e,
      full_name: emp ? emp.full_name : '',
      position: emp ? emp.position : ''
    };
  });
}

function getEvaluation(id) {
  const master = getSheetData('evaluations_master').find(e => e.evaluation_id === id);
  if (!master) throw new Error('Not found');
  
  const emp = getSheetData('employees').find(e => e.employee_id === master.employee_id);
  master.full_name = emp ? emp.full_name : '';
  master.position = emp ? emp.position : '';
  
  const leave = getSheetData('leave_records').find(e => e.evaluation_id === id);
  const scores = getSheetData('evaluation_scores').filter(e => e.evaluation_id === id);
  
  return { master, leave, scores };
}

function submitCommitteeScores(payload) {
  const { evaluation_id, evaluator_name, committee_scores } = payload;
  
  const scoreSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('evaluation_scores');
  const scoreData = scoreSheet.getDataRange().getValues();
  
  // Check duplicate
  const evalIdIdx = scoreData[0].indexOf('evaluation_id');
  const typeIdx = scoreData[0].indexOf('evaluator_type');
  const nameIdx = scoreData[0].indexOf('evaluator_name');
  
  for (let i = 1; i < scoreData.length; i++) {
    if (scoreData[i][evalIdIdx] === evaluation_id && 
        scoreData[i][typeIdx] === 'COMMITTEE' && 
        scoreData[i][nameIdx] === evaluator_name) {
      throw new Error('กรรมการท่านนี้ได้ประเมินไปแล้ว');
    }
  }

  committee_scores.forEach((score, index) => {
    scoreSheet.appendRow([
      evaluation_id, 'COMMITTEE', evaluator_name, index + 1, score
    ]);
  });

  // Calculate average
  const allScores = getSheetData('evaluation_scores').filter(e => e.evaluation_id === evaluation_id && e.evaluator_type === 'COMMITTEE');
  
  // Need to include the newly added scores
  committee_scores.forEach((score, index) => {
    allScores.push({
      evaluation_id, evaluator_type: 'COMMITTEE', evaluator_name, item_no: index + 1, score
    });
  });

  const evaluatorTotals = {};
  allScores.forEach(s => {
    if (!evaluatorTotals[s.evaluator_name]) evaluatorTotals[s.evaluator_name] = 0;
    evaluatorTotals[s.evaluator_name] += Number(s.score);
  });

  const evaluatorCount = Object.keys(evaluatorTotals).length;
  const totalSum = Object.values(evaluatorTotals).reduce((sum, val) => sum + val, 0);
  const avgScore = Number((totalSum / evaluatorCount).toFixed(2));

  let level = 'ปรับปรุง';
  if (avgScore >= 90) level = 'ดีเด่น';
  else if (avgScore >= 80) level = 'ดีมาก';
  else if (avgScore >= 70) level = 'ดี';
  else if (avgScore >= 61) level = 'พอใช้';

  let contractResult = 'ไม่ต่อสัญญาจ้าง';
  if (avgScore >= 70) contractResult = 'ต่อสัญญาจ้าง';
  else if (avgScore >= 61) contractResult = 'ปรับปรุงก่อนต่อ';

  const masterSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('evaluations_master');
  const masterData = masterSheet.getDataRange().getValues();
  const mEvalIdIdx = masterData[0].indexOf('evaluation_id');
  
  for (let i = 1; i < masterData.length; i++) {
    if (masterData[i][mEvalIdIdx] === evaluation_id) {
      masterSheet.getRange(i + 1, masterData[0].indexOf('status') + 1).setValue('UNDER_REVIEW');
      masterSheet.getRange(i + 1, masterData[0].indexOf('avg_score') + 1).setValue(avgScore);
      masterSheet.getRange(i + 1, masterData[0].indexOf('level') + 1).setValue(level);
      masterSheet.getRange(i + 1, masterData[0].indexOf('contract_result') + 1).setValue(contractResult);
      break;
    }
  }

  return { success: true };
}

function getDashboardData(fiscalYear) {
  let master = getSheetData('evaluations_master');
  if (fiscalYear) {
    master = master.filter(e => e.fiscal_year == fiscalYear);
  }
  
  const total = master.length;
  const avgScore = total > 0 ? (master.reduce((sum, e) => sum + Number(e.avg_score || 0), 0) / total).toFixed(2) : 0;
  
  const contractRenew = master.filter(e => e.contract_result === 'ต่อสัญญาจ้าง').length;
  const contractImprove = master.filter(e => e.contract_result === 'ปรับปรุงก่อนต่อ').length;
  const contractTerminate = master.filter(e => e.contract_result === 'ไม่ต่อสัญญาจ้าง').length;

  const levelCounts = {
    'ดีเด่น': master.filter(e => e.level === 'ดีเด่น').length,
    'ดีมาก': master.filter(e => e.level === 'ดีมาก').length,
    'ดี': master.filter(e => e.level === 'ดี').length,
    'พอใช้': master.filter(e => e.level === 'พอใช้').length,
    'ปรับปรุง': master.filter(e => e.level === 'ปรับปรุง').length,
  };

  return {
    summary: { total, avgScore, contractRenew, contractImprove, contractTerminate },
    levelCounts,
    evaluations: master
  };
}
