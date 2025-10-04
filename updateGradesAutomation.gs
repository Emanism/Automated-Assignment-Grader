/**
 *––– Fuzzy-matching helpers –––
 */
function levenshteinDistance(a, b) {
  a = a.toLowerCase(); b = b.toLowerCase();
  var m = a.length, n = b.length,
      dp = Array(m+1).fill().map((_,i) => [i]);
  dp[0] = Array(n+1).fill(0).map((_,j) => j);
  for (var i = 1; i <= m; i++) {
    for (var j = 1; j <= n; j++) {
      var cost = a[i-1] === b[j-1] ? 0 : 1;
      dp[i][j] = Math.min(
        dp[i-1][j] + 1,
        dp[i][j-1] + 1,
        dp[i-1][j-1] + cost
      );
    }
  }
  return dp[m][n];
}

function similarity(a, b) {
  var dist = levenshteinDistance(a, b);
  return (a.length + b.length - dist) / (a.length + b.length);
}

function findBestMatch(name, list) {
  var best = { index:-1, score:0 };
  list.forEach(function(candidate, i) {
    var score = similarity(name, candidate);
    if (score > best.score) best = { index:i, score:score };
  });
  return best;
}

/**
 *––– Entry point: loops your Config tab and updates every bootcamp sheet –––
 */
function updateAllGrades() {
  var ss     = SpreadsheetApp.openById('16jYJVyYnn7ZE9xiF1wF0QA_YV7oI9sJzQtQcfJjdj_8');
  var config = ss.getSheetByName('Config');
  if (!config) {
    throw new Error(
      'Config sheet not found. Rename your tab exactly to "Config" or ' +
      'update this script’s getSheetByName argument.'
    );
  }
  
  var rows = config.getRange(2,1, config.getLastRow()-1, 4).getValues();
  rows.forEach(function(r,i){
    var bootcamp = r[0], courseId = r[2].toString(), tab = r[3];
    if (!courseId || !tab) {
      Logger.log(`Row ${i+2}: missing Course ID or Tab – skipping.`);
      return;
    }
    Logger.log(`▶ ${bootcamp} → ${tab}`);
    updateGradesForCourse(ss, courseId, tab);
  });
}

/**
 *––– For one courseId/tab: pull submissions & write 0/1/grade –––
 */

function updateGradesForCourse(ss, courseId, sheetName) {
  Logger.log(`Opening sheet "${sheetName}" in ${ss.getId()}`);
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    Logger.log(`❌ Sheet not found: "${sheetName}"`);
    return;
  }
  
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log(`⚠️ No students listed in "${sheetName}"`);
    return;
  }
  
  // read names from col B
  var studentNames = sheet
    .getRange(2, 2, lastRow-1, 1)
    .getValues()
    .map(r=>r[0]);
  Logger.log(` • ${studentNames.length} students loaded: ` +
             studentNames.slice(0,5).join(', ') + '…');
  
  // existing headers  (we’ll append new ones as needed)
  var headers = sheet.getRange(1,1,1,sheet.getLastColumn())
                     .getValues()[0];
  
  // fetch coursework
  var cwList = (Classroom.Courses.CourseWork.list(courseId)
                 .courseWork) || [];
  cwList.forEach(function(cw){
    var title = cw.title;
    var colIdx = headers.indexOf(title);
    if (colIdx === -1) {
      colIdx = headers.length;
      sheet.getRange(1, colIdx+1).setValue(title);
      headers.push(title);
      Logger.log(` + Added column for "${title}" at ${colIdx+1}`);
    }
    
    // fetch ALL studentSubmissions (including unsubmitted)
    var subs = (Classroom.Courses.CourseWork.StudentSubmissions
                   .list(courseId, cw.id)
                   .studentSubmissions) || [];
    subs.forEach(function(sub){
      // decide what to write
      var val;
      if (sub.assignedGrade !== undefined) {
        val = sub.assignedGrade;
      } 
      else if (sub.numericGrade !== undefined) {
        val = sub.numericGrade;
      } 
      else if (sub.state === 'TURNED_IN') {
        val = 1;
      } 
      else {
        val = 0;
      }
      
      // fetch name + fuzzy match
      try {
        var fullName = Classroom.UserProfiles.get(sub.userId)
                          .name.fullName;
        var match = findBestMatch(fullName, studentNames);
        if (match.score >= 0.5) {
          var row = match.index + 2;
          Logger.log(`   ✓ ${fullName} → ${studentNames[match.index]} ` +
                     `(r${row},c${colIdx+1}) = ${val}`);
          sheet.getRange(row, colIdx+1).setValue(val);
        } else {
          Logger.log(`   ✗ No good match for ${fullName} (score ${match.score})`);
        }
      } catch(e) {
        Logger.log(`   ⚠️ Error fetching profile ${sub.userId}: ${e.message}`);
      }
    });
  });
  
  Logger.log(`✅ Finished "${sheetName}"`);
}

function updateSingleBootcamp(courseId, sheetName) {
  var ss = SpreadsheetApp.openById('16jYJVyYnn7ZE9xiF1wF0QA_YV7oI9sJzQtQcfJjdj_8');
  updateGradesForCourse(ss, courseId, sheetName);
}

// ── Wrappers ──

function updateDA06Black() {
  updateSingleBootcamp('700159948347', 'DA Cohort 06 (Black)');
}
function updateDA06White() {
  updateSingleBootcamp('769770012182', 'DA Cohort 06 (White)');
}
function updateDS12() {
  updateSingleBootcamp('769483424711', 'DS Bootcamp Cohort 12');
}
function updateAIBootcampCohort2() {
  updateSingleBootcamp('769838083781', 'AI Bootcamp Cohort 2');
}
function updateDS13() {
  updateSingleBootcamp('774393167867', 'DS Bootcamp Cohort 13');
}
function updateDA07Green() {
  updateSingleBootcamp('774640537837', 'DA Cohort 07 (Green)');
}
function updateDA07Blue(){
  updateSingleBootcamp('799680500535', 'DA Cohort 07 (Blue)');
}