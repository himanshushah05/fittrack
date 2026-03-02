function formatHeader(sheet, numCols) {
  var range = sheet.getRange(1, 1, 1, numCols);
  range.setFontWeight('bold');
  range.setBackground('#0e0e0e');
  range.setFontColor('#b5f23c');
  sheet.setFrozenRows(1);
}

function upsertRow(sheet, date, rowData) {
  var all = sheet.getDataRange().getValues();
  for (var i = 1; i < all.length; i++) {
    if (all[i][0] === date) {
      sheet.getRange(i + 1, 1, 1, rowData.length).setValues([rowData]);
      return;
    }
  }
  sheet.appendRow(rowData);
}

function deleteRowsByDate(sheet, date) {
  var all = sheet.getDataRange().getValues();
  for (var i = all.length - 1; i >= 1; i--) {
    if (all[i][0] === date) {
      sheet.deleteRow(i + 1);
    }
  }
}

function setupSheets(ss) {
  var summary = ss.getSheetByName('Summary');
  if (!summary) {
    summary = ss.insertSheet('Summary');
    summary.getRange(1, 1, 1, 8).setValues([['Date','Weight','Exercises','Sets','Water','Mood','Duration','Meals']]);
    formatHeader(summary, 8);
  }

  var workouts = ss.getSheetByName('Workouts');
  if (!workouts) {
    workouts = ss.insertSheet('Workouts');
    workouts.getRange(1, 1, 1, 7).setValues([['Date','Exercise','Muscle','Type','Set','Weight','Reps']]);
    formatHeader(workouts, 7);
  }

  var meals = ss.getSheetByName('Meals');
  if (!meals) {
    meals = ss.insertSheet('Meals');
    meals.getRange(1, 1, 1, 6).setValues([['Date','Meal Time','Food','Protein','Calories','Status']]);
    formatHeader(meals, 6);
  }

  var supps = ss.getSheetByName('Supplements');
  if (!supps) {
    supps = ss.insertSheet('Supplements');
    supps.getRange(1, 1, 1, 8).setValues([['Date','B12','VitD3','Creatine','Omega3','Magnesium','Zinc','Total']]);
    formatHeader(supps, 8);
  }

  return { summary: summary, workouts: workouts, meals: meals, supps: supps };
}

function syncData(ss, date, d) {
  var tabs = setupSheets(ss);

  // SUMMARY
  var mealsDone = 0;
  if (d.mealChecks) {
    var mk = Object.keys(d.mealChecks);
    for (var i = 0; i < mk.length; i++) {
      if (d.mealChecks[mk[i]]) { mealsDone++; }
    }
  }
  var totalSets = 0;
  if (d.exercises) {
    for (var i = 0; i < d.exercises.length; i++) {
      totalSets += d.exercises[i].sets.length;
    }
  }
  upsertRow(tabs.summary, date, [
    date,
    d.weight || '',
    d.exercises ? d.exercises.length : 0,
    totalSets,
    d.water || 0,
    d.mood || '',
    d.duration || 0,
    mealsDone + '/7'
  ]);

  // WORKOUTS
  deleteRowsByDate(tabs.workouts, date);
  if (d.exercises && d.exercises.length > 0) {
    var wRows = [];
    for (var i = 0; i < d.exercises.length; i++) {
      var ex = d.exercises[i];
      for (var j = 0; j < ex.sets.length; j++) {
        wRows.push([date, ex.name, ex.muscle, ex.type, j + 1, ex.sets[j].weight, ex.sets[j].reps]);
      }
    }
    if (wRows.length > 0) {
      tabs.workouts.getRange(tabs.workouts.getLastRow() + 1, 1, wRows.length, 7).setValues(wRows);
    }
  }

  // MEALS
  deleteRowsByDate(tabs.meals, date);
  var mealMap = [
    ['em', 'Early Morning',  'Oats + Chia + Banana', 10, 280],
    ['bk', 'Breakfast',      'Paneer Bhurji + Rotis', 25, 450],
    ['mm', 'Mid-Morning',    'Greek Yogurt + Nuts', 20, 280],
    ['lu', 'Lunch',          'Dal + Rajma + Rice', 22, 500],
    ['pw', 'Pre-Workout',    'Banana + Peanut Butter', 10, 320],
    ['di', 'Dinner',         'Tofu / Soya Chunks', 28, 450],
    ['bb', 'Before Bed',     'Warm Milk / Curd', 8, 120]
  ];
  var mRows = [];
  for (var i = 0; i < mealMap.length; i++) {
    var ml = mealMap[i];
    var done = (d.mealChecks && d.mealChecks[ml[0]]) ? 'Done' : 'Skipped';
    mRows.push([date, ml[1], ml[2], ml[3], ml[4], done]);
  }
  if (d.meals && d.meals.length > 0) {
    for (var i = 0; i < d.meals.length; i++) {
      var cm = d.meals[i];
      mRows.push([date, cm.time, cm.name, cm.protein || 0, cm.calories || 0, 'Custom']);
    }
  }
  if (mRows.length > 0) {
    tabs.meals.getRange(tabs.meals.getLastRow() + 1, 1, mRows.length, 6).setValues(mRows);
  }

  // SUPPLEMENTS
  var sc = d.suppChecks || {};
  var taken = 0;
  var suppVals = [sc.s1, sc.s2, sc.s3, sc.s4, sc.s5, sc.s6];
  for (var i = 0; i < suppVals.length; i++) {
    if (suppVals[i]) { taken++; }
  }
  upsertRow(tabs.supps, date, [
    date,
    sc.s1 ? 'Yes' : 'No',
    sc.s2 ? 'Yes' : 'No',
    sc.s3 ? 'Yes' : 'No',
    sc.s4 ? 'Yes' : 'No',
    sc.s5 ? 'Yes' : 'No',
    sc.s6 ? 'Yes' : 'No',
    taken + '/6'
  ]);
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    if (data.action === 'sync') {
      syncData(ss, data.date, data.dayData);
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', date: data.date }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', msg: 'Unknown action' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', msg: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', msg: 'FitTrack ready!' }))
    .setMimeType(ContentService.MimeType.JSON);
}
