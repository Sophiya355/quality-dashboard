/**
 * Google Apps Script Backend for Quality Analytics Dashboard.
 * Supports Two-Way Synchronization (Bi-directional):
 * - doGet(e): Reads all sheets into clean JSON for the dashboard.
 * - doPost(e): Receives edits from the dashboard and updates Google Sheets in real-time.
 */

// 1. READ: Fetch all sheets data
function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = ss.getSheets();
    var payload = {
      status: 'success',
      timestamp: new Date().toISOString(),
      data: {}
    };

    sheets.forEach(function(sheet) {
      var sheetName = sheet.getName().toLowerCase().replace(/[^a-z0-9_]/g, '_');
      var values = sheet.getDataRange().getValues();

      if (values.length < 2) {
        payload.data[sheetName] = [];
        return;
      }

      var headers = values[0].map(function(h) {
        return String(h).trim().toLowerCase().replace(/[^a-z0-9_]/g, '_');
      });

      var rows = [];
      for (var i = 1; i < values.length; i++) {
        var row = values[i];
        if (row.every(function(c) { return c === ""; })) continue;

        var obj = {};
        for (var j = 0; j < headers.length; j++) {
          var val = row[j];
          if (val instanceof Date) {
            val = Utilities.formatDate(val, ss.getSpreadsheetTimeZone(), "yyyy-MM-dd HH:mm:ss");
          }
          obj[headers[j]] = val;
        }
        rows.push(obj);
      }
      payload.data[sheetName] = rows;
    });

    return responseJSON(payload);

  } catch (err) {
    return responseJSON({ status: 'error', message: err.toString() });
  }
}

// 2. WRITE: Receive edits from webpage and update Google Sheet
function doPost(e) {
  try {
    var raw = e.postData ? e.postData.contents : "";
    var body = {};
    if (raw) {
      try {
        body = JSON.parse(raw);
      } catch (ex) {
        body = e.parameter || {};
      }
    } else {
      body = e.parameter || {};
    }

    var action = body.action || 'update_rma';
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = ss.getSheets();

    // Find the RMA sheet tab
    var rmaSheet = null;
    for (var i = 0; i < sheets.length; i++) {
      var sName = sheets[i].getName().toLowerCase();
      if (sName.indexOf('rma') !== -1) {
        rmaSheet = sheets[i];
        break;
      }
    }
    // Fallback: check columns
    if (!rmaSheet) {
      for (var i = 0; i < sheets.length; i++) {
        var vals = sheets[i].getDataRange().getValues();
        if (vals.length > 0) {
          var h = vals[0].join(' ').toLowerCase();
          if (h.indexOf('rma') !== -1 || h.indexOf('gate') !== -1) {
            rmaSheet = sheets[i];
            break;
          }
        }
      }
    }
    if (!rmaSheet) rmaSheet = sheets[0];

    var data = rmaSheet.getDataRange().getValues();
    if (data.length < 1) {
      return responseJSON({ status: 'error', message: 'RMA sheet is empty or has no header row.' });
    }

    var headers = data[0].map(function(h) {
      return String(h).trim().toLowerCase().replace(/[^a-z0-9_]/g, '_');
    });

    // ACTION A: Update existing RMA order
    if (action === 'update_rma') {
      var rmaColIdx = -1;
      for (var c = 0; c < headers.length; c++) {
        if (headers[c].indexOf('rma') !== -1 && headers[c].indexOf('type') === -1) {
          rmaColIdx = c;
          break;
        }
      }
      if (rmaColIdx === -1) rmaColIdx = 0;

      var targetRowIdx = -1;
      for (var r = 1; r < data.length; r++) {
        if (String(data[r][rmaColIdx]).trim() === String(body.rmaNumber).trim()) {
          targetRowIdx = r + 1; // 1-indexed for Spreadsheet API
          break;
        }
      }

      if (targetRowIdx === -1) {
        return responseJSON({ status: 'error', message: 'RMA Order ' + body.rmaNumber + ' not found in sheet.' });
      }

      // Update cells
      for (var c = 0; c < headers.length; c++) {
        var col = headers[c].replace(/[\s_-]/g, '');
        if (col.indexOf('project') !== -1 && body.project !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.project);
        } else if (col.indexOf('gatepass') !== -1 && body.gatePassNo !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.gatePassNo);
        } else if (col.indexOf('status') !== -1 && col.indexOf('postatus') === -1 && col.indexOf('ageing') === -1 && body.status !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.status);
        } else if ((col.indexOf('completed') !== -1 || col.indexOf('compqty') !== -1) && body.completedQty !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.completedQty);
        } else if ((col.indexOf('remin') !== -1 || col.indexOf('remain') !== -1) && body.remainingQty !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.remainingQty);
        } else if (col.indexOf('total') !== -1 && body.totalQty !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.totalQty);
        } else if (col.indexOf('postatus') !== -1 && body.poStatus !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.poStatus);
        } else if (col.indexOf('shipped') !== -1 && body.shippedDate !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.shippedDate);
        } else if (col.indexOf('invoice') !== -1 && body.invoice !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.invoice);
        } else if (col === 'ageing' && body.ageing !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.ageing);
        } else if (col.indexOf('ageingstatus') !== -1 && body.ageingStatus !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.ageingStatus);
        } else if (col.indexOf('type') !== -1 && body.type !== undefined) {
          rmaSheet.getRange(targetRowIdx, c + 1).setValue(body.type);
        }
      }

      return responseJSON({
        status: 'success',
        message: 'Updated RMA ' + body.rmaNumber + ' on row ' + targetRowIdx,
        updatedRow: targetRowIdx
      });
    }

    // ACTION B: Add new RMA order
    if (action === 'add_rma') {
      var newRow = [];
      for (var c = 0; c < headers.length; c++) {
        var col = headers[c].replace(/[\s_-]/g, '');
        if (col.indexOf('rma') !== -1 && col.indexOf('type') === -1 && col.indexOf('status') === -1) {
          newRow.push(body.rmaNumber || "");
        } else if (col.indexOf('project') !== -1) {
          newRow.push(body.project || "");
        } else if (col.indexOf('gatepass') !== -1) {
          newRow.push(body.gatePassNo || "");
        } else if (col.indexOf('initiated') !== -1) {
          newRow.push(body.initiatedDate || Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "yyyy-MM-dd"));
        } else if (col.indexOf('linetransfer') !== -1) {
          newRow.push(body.lineTransferDate || "-");
        } else if (col.indexOf('expiry') !== -1) {
          newRow.push(body.expiryDate || "-");
        } else if (col.indexOf('ageingstatus') !== -1) {
          newRow.push(body.ageingStatus || "On Track");
        } else if (col === 'ageing') {
          newRow.push(body.ageing || 0);
        } else if (col.indexOf('total') !== -1) {
          newRow.push(body.totalQty || 0);
        } else if (col.indexOf('completed') !== -1) {
          newRow.push(body.completedQty || 0);
        } else if (col.indexOf('remin') !== -1 || col.indexOf('remain') !== -1) {
          newRow.push(body.remainingQty || 0);
        } else if (col.indexOf('type') !== -1) {
          newRow.push(body.type || "Customer Return");
        } else if (col.indexOf('shipped') !== -1) {
          newRow.push(body.shippedDate || "Pending");
        } else if (col.indexOf('status') !== -1 && col.indexOf('po') === -1) {
          newRow.push(body.status || "Open");
        } else if (col.indexOf('invoice') !== -1) {
          newRow.push(body.invoice || "Pending");
        } else if (col.indexOf('po') !== -1) {
          newRow.push(body.poStatus || "Pending");
        } else {
          newRow.push("");
        }
      }

      rmaSheet.appendRow(newRow);
      return responseJSON({
        status: 'success',
        message: 'Successfully added new RMA ' + body.rmaNumber,
        newRow: rmaSheet.getLastRow()
      });
    }

    // ACTION C: Update Monthly Yield
    if (action === 'update_monthly_yield') {
      var yieldSheet = null;

      // 1. Exact Name match: prioritize user's active 'YEILD' tab!
      for (var i = 0; i < sheets.length; i++) {
        var sName = sheets[i].getName().toLowerCase();
        if (sName === 'yeild' || sName === 'yield') {
          yieldSheet = sheets[i];
          break;
        }
      }

      // 2. Content-based search: inspect all sheets for Matrix layout or 'Metric / Month'
      if (!yieldSheet) {
        for (var i = 0; i < sheets.length; i++) {
          var s = sheets[i];
          var sName = s.getName().toLowerCase();
          if (sName.indexOf('lead') !== -1 || sName.indexOf('rma') !== -1 || sName.indexOf('dppm') !== -1) continue;

          var v = s.getDataRange().getValues();
          if (v.length > 0) {
            var row0 = (v[0] || []).join(' ').toLowerCase();
            var row1 = (v.length > 1 ? (v[1] || []).join(' ') : '').toLowerCase();
            if (row0.indexOf('metric') !== -1 || row0.indexOf('jan-26') !== -1 || row0.indexOf('jan_26') !== -1 || row1.indexOf('yield') !== -1 || row1.indexOf('yeild') !== -1) {
              yieldSheet = s;
              break;
            }
          }
        }
      }

      // 3. Name-based fallback: match 'monthly'
      if (!yieldSheet) {
        for (var i = 0; i < sheets.length; i++) {
          var sName = sheets[i].getName().toLowerCase();
          if (sName.indexOf('lead') !== -1 || sName.indexOf('rma') !== -1 || sName.indexOf('dppm') !== -1) continue;
          if (sName.indexOf('monthly') !== -1) {
            yieldSheet = sheets[i];
            break;
          }
        }
      }

      // 4. Fallback: create tab (match user's sheet tab name 'YEILD')
      if (!yieldSheet) {
        yieldSheet = ss.insertSheet('YEILD');
      }

      var targetProject = (body.project || 'ALL').trim();
      var months = body.months || ['Jan-26', 'Feb-26', 'Mar-26', 'Apr-26', 'May-26', 'Jun-26', 'Jul-26', 'Aug-26', 'Sep-26', 'Oct-26', 'Nov-26', 'Dec-26'];
      var yieldPct = body.yieldPct || [];
      var targetPct = body.targetPct || [];
      var inspected = body.inspected || [];
      var rejected = body.rejected || [];

      // Auto-compute Yield % if inspected and rejected exist but yieldPct is empty
      for (var m = 0; m < months.length; m++) {
        var insp = inspected[m];
        var rej = rejected[m];
        if ((yieldPct[m] === null || yieldPct[m] === undefined || yieldPct[m] === '') && insp !== null && insp !== undefined && insp !== '' && rej !== null && rej !== undefined && rej !== '') {
          var numInsp = Number(insp);
          var numRej = Number(rej);
          if (!isNaN(numInsp) && numInsp > 0 && !isNaN(numRej)) {
            yieldPct[m] = +(((numInsp - numRej) / numInsp) * 100).toFixed(2);
          }
        }
      }

      // Check existing layout format in sheet
      var existingData = yieldSheet.getDataRange().getValues();
      var isMatrix = false;
      var hasProjectCol = false;
      var isSingleColColumnar = false;

      if (existingData.length >= 1 && existingData[0].length > 0) {
        var firstCell = String(existingData[0][0] || '').toLowerCase().trim();
        if (firstCell.indexOf('metric') !== -1) {
          isMatrix = true;
        } else if (firstCell.indexOf('project') !== -1) {
          hasProjectCol = true;
        } else if (firstCell.indexOf('month') !== -1) {
          isSingleColColumnar = true;
        }
      }

      // Default to multi-project columnar if new sheet, or if project column is detected, or if body.project is provided
      if (!isMatrix && !isSingleColColumnar) {
        hasProjectCol = true;
      }

      if (hasProjectCol) {
        // Multi-project Columnar layout: ['Project', 'Month', 'YIELD %', 'Target %', 'Total Inspected', 'Qty Rejected']
        var headers = ['Project', 'Month', 'YIELD %', 'Target %', 'Total Inspected', 'Qty Rejected'];
        var preservedRows = [];

        // Read and preserve rows from all other projects
        if (existingData.length >= 2) {
          for (var r = 1; r < existingData.length; r++) {
            var rowProj = String(existingData[r][0] || '').trim();
            if (rowProj && rowProj.toLowerCase() !== targetProject.toLowerCase()) {
              preservedRows.push(existingData[r]);
            }
          }
        }

        // Generate updated 12-month rows for targetProject
        var newProjectRows = [];
        for (var m = 0; m < months.length; m++) {
          newProjectRows.push([
            targetProject,
            months[m],
            yieldPct[m] !== null && yieldPct[m] !== undefined && yieldPct[m] !== '' ? yieldPct[m] : '',
            targetPct[m] !== null && targetPct[m] !== undefined && targetPct[m] !== '' ? targetPct[m] : 95,
            inspected[m] !== null && inspected[m] !== undefined && inspected[m] !== '' ? inspected[m] : '',
            rejected[m] !== null && rejected[m] !== undefined && rejected[m] !== '' ? rejected[m] : ''
          ]);
        }

        var allRows = [headers].concat(preservedRows).concat(newProjectRows);
        yieldSheet.clear();
        yieldSheet.getRange(1, 1, allRows.length, headers.length).setValues(allRows);

      } else if (isSingleColColumnar) {
        // Single project columnar layout: ['Month', 'YIELD %', 'Target %', 'Total Inspected', 'Qty Rejected']
        yieldSheet.getRange(1, 1, 1, 5).setValues([['Month', 'YIELD %', 'Target %', 'Total Inspected', 'Qty Rejected']]);
        var rowsToWrite = [];
        for (var m = 0; m < months.length; m++) {
          rowsToWrite.push([
            months[m],
            yieldPct[m] !== null && yieldPct[m] !== undefined && yieldPct[m] !== '' ? yieldPct[m] : '',
            targetPct[m] !== null && targetPct[m] !== undefined && targetPct[m] !== '' ? targetPct[m] : 95,
            inspected[m] !== null && inspected[m] !== undefined && inspected[m] !== '' ? inspected[m] : '',
            rejected[m] !== null && rejected[m] !== undefined && rejected[m] !== '' ? rejected[m] : ''
          ]);
        }
        yieldSheet.getRange(2, 1, rowsToWrite.length, 5).setValues(rowsToWrite);

      } else {
        // Horizontal matrix format (matching user's Excel/Sheets layout)
        var matrixRows = [
          ['Metric / Month'].concat(months),
          ['YIELD %'].concat(months.map(function(_, idx) { return yieldPct[idx] !== null && yieldPct[idx] !== undefined && yieldPct[idx] !== '' ? yieldPct[idx] : ''; })),
          ['Target %'].concat(months.map(function(_, idx) { return targetPct[idx] !== null && targetPct[idx] !== undefined && targetPct[idx] !== '' ? targetPct[idx] : 95; })),
          ['Total Inspected'].concat(months.map(function(_, idx) { return inspected[idx] !== null && inspected[idx] !== undefined && inspected[idx] !== '' ? inspected[idx] : ''; })),
          ['Qty Rejected'].concat(months.map(function(_, idx) { return rejected[idx] !== null && rejected[idx] !== undefined && rejected[idx] !== '' ? rejected[idx] : ''; }))
        ];
        yieldSheet.getRange(1, 1, matrixRows.length, matrixRows[0].length).setValues(matrixRows);
      }

      return responseJSON({
        status: 'success',
        message: 'Successfully updated Monthly Yield in sheet tab: ' + yieldSheet.getName(),
        updatedAt: new Date().toISOString()
      });
    }

    // ACTION D: Update Monthly DPPM
    if (action === 'update_monthly_dppm') {
      var dppmSheet = null;

      // 1. Exact Name match: prioritize 'DPPM'
      for (var i = 0; i < sheets.length; i++) {
        var sName = sheets[i].getName().toLowerCase();
        if (sName === 'dppm') {
          dppmSheet = sheets[i];
          break;
        }
      }

      // 2. Fallback: create tab 'DPPM'
      if (!dppmSheet) {
        dppmSheet = ss.insertSheet('DPPM');
      }

      var targetProject = (body.project || 'ALL').trim();
      var months = body.months || ['Jan-26', 'Feb-26', 'Mar-26', 'Apr-26', 'May-26', 'Jun-26', 'Jul-26', 'Aug-26', 'Sep-26', 'Oct-26', 'Nov-26', 'Dec-26'];
      var dppmVals = body.dppm || [];
      var qpVals = body.inspected || body.qp || [];
      var qdVals = body.defective || body.qd || [];

      // Auto-compute DPPM if QP and QD exist but DPPM is null/empty
      for (var m = 0; m < months.length; m++) {
        var qp = qpVals[m];
        var qd = qdVals[m];
        if ((dppmVals[m] === null || dppmVals[m] === undefined || dppmVals[m] === '') && qp !== null && qp !== undefined && qp !== '' && qd !== null && qd !== undefined && qd !== '') {
          var numQp = Number(qp);
          var numQd = Number(qd);
          if (!isNaN(numQp) && numQp > 0 && !isNaN(numQd)) {
            dppmVals[m] = Math.round((numQd / numQp) * 1000000);
          }
        }
      }

      var existingData = dppmSheet.getDataRange().getValues();
      var isMatrix = false;
      var hasProjectCol = false;

      if (existingData.length >= 1 && existingData[0].length > 0) {
        var firstCell = String(existingData[0][0] || '').toLowerCase().trim();
        if (firstCell.indexOf('metric') !== -1) {
          isMatrix = true;
        } else {
          hasProjectCol = true;
        }
      } else {
        hasProjectCol = true;
      }

      if (hasProjectCol) {
        // Multi-project Columnar layout: ['Project', 'Month', 'DPPM', 'QP', 'QD']
        var headers = ['Project', 'Month', 'DPPM', 'QP', 'QD'];
        var preservedRows = [];

        // Preserve rows from other projects
        if (existingData.length >= 2) {
          for (var r = 1; r < existingData.length; r++) {
            var rowProj = String(existingData[r][0] || '').trim();
            if (rowProj && rowProj.toLowerCase() !== targetProject.toLowerCase()) {
              preservedRows.push(existingData[r].slice(0, 5));
            }
          }
        }

        // Generate updated 12-month rows for targetProject
        var newProjectRows = [];
        for (var m = 0; m < months.length; m++) {
          newProjectRows.push([
            targetProject,
            months[m],
            dppmVals[m] !== null && dppmVals[m] !== undefined && dppmVals[m] !== '' ? dppmVals[m] : '',
            qpVals[m] !== null && qpVals[m] !== undefined && qpVals[m] !== '' ? qpVals[m] : '',
            qdVals[m] !== null && qdVals[m] !== undefined && qdVals[m] !== '' ? qdVals[m] : ''
          ]);
        }

        var allRows = [headers].concat(preservedRows).concat(newProjectRows);
        dppmSheet.clear();
        dppmSheet.getRange(1, 1, allRows.length, headers.length).setValues(allRows);

      } else {
        // Horizontal matrix format
        var matrixRows = [
          ['Metric / Month'].concat(months),
          ['DPPM'].concat(months.map(function(_, idx) { return dppmVals[idx] !== null && dppmVals[idx] !== undefined && dppmVals[idx] !== '' ? dppmVals[idx] : ''; })),
          ['Target (≤500)'].concat(months.map(function() { return 500; })),
          ['QP'].concat(months.map(function(_, idx) { return qpVals[idx] !== null && qpVals[idx] !== undefined && qpVals[idx] !== '' ? qpVals[idx] : ''; })),
          ['QD'].concat(months.map(function(_, idx) { return qdVals[idx] !== null && qdVals[idx] !== undefined && qdVals[idx] !== '' ? qdVals[idx] : ''; }))
        ];
        dppmSheet.getRange(1, 1, matrixRows.length, matrixRows[0].length).setValues(matrixRows);
      }

      return responseJSON({
        status: 'success',
        message: 'Successfully updated Monthly DPPM in sheet tab: ' + dppmSheet.getName(),
        updatedAt: new Date().toISOString()
      });
    }

    return responseJSON({ status: 'error', message: 'Unknown action: ' + action });

  } catch (err) {
    return responseJSON({ status: 'error', message: err.toString() });
  }
}

function responseJSON(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ------------------------------------------------------------------------
// 3. AUTO-CALCULATION TRIGGERS (Option 2: Permanent Live Calculation)
// ------------------------------------------------------------------------

/**
 * Runs automatically whenever any cell is edited in Google Sheets.
 * Permanently calculates and writes DPPM to Col C when QP (Col D) or QD (Col E) changes.
 */
function onEdit(e) {
  if (!e || !e.source) return;
  var sheet = e.source.getActiveSheet();
  var sheetName = sheet.getName().toLowerCase().replace(/[\s_-]/g, '');

  // A. DPPM Tab automatic calculation
  if (sheetName === 'dppm') {
    var range = e.range;
    var startRow = range.getRow();
    var numRows = range.getNumRows();
    var startCol = range.getColumn();
    var numCols = range.getNumColumns();
    var endCol = startCol + numCols - 1;

    // Check if edited range intersects with Col 4 (QP) or Col 5 (QD)
    if (endCol >= 4 && startCol <= 5) {
      for (var r = Math.max(2, startRow); r <= startRow + numRows - 1; r++) {
        var qpVal = sheet.getRange(r, 4).getValue();
        var qdVal = sheet.getRange(r, 5).getValue();
        var qp = Number(qpVal);
        var qd = Number(qdVal);

        if (qpVal !== "" && !isNaN(qp) && qp > 0 && !isNaN(qd)) {
          var dppm = Math.round((qd / qp) * 1000000);
          sheet.getRange(r, 3).setValue(dppm); // Permanently writes calculated DPPM into Col C
        } else if (qpVal === "" || qp === 0) {
          sheet.getRange(r, 3).setValue("");
        }
      }
    }
  }

  // B. YEILD Tab automatic calculation (Yield % in Col 3 from Col 5 Inspected & Col 6 Rejected)
  if (sheetName === 'yeild' || sheetName === 'yield') {
    var range = e.range;
    var startRow = range.getRow();
    var numRows = range.getNumRows();
    var startCol = range.getColumn();
    var numCols = range.getNumColumns();
    var endCol = startCol + numCols - 1;

    if (endCol >= 5 && startCol <= 6) {
      for (var r = Math.max(2, startRow); r <= startRow + numRows - 1; r++) {
        var inspVal = sheet.getRange(r, 5).getValue();
        var rejVal = sheet.getRange(r, 6).getValue();
        var insp = Number(inspVal);
        var rej = Number(rejVal);

        if (inspVal !== "" && !isNaN(insp) && insp > 0 && !isNaN(rej)) {
          var yieldPct = +(((insp - rej) / insp) * 100).toFixed(2);
          sheet.getRange(r, 3).setValue(yieldPct);
        }
      }
    }
  }
}

/**
 * Custom Menu in Google Sheets: allows running one-click recalculation across all rows
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('⚡ Quality Dashboard')
    .addItem('Recalculate All DPPM', 'recalculateAllDppm')
    .addToUi();
}

/**
 * Manually recalculate all rows in the DPPM tab at once
 */
function recalculateAllDppm() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = null;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().toLowerCase() === 'dppm') {
      sheet = sheets[i];
      break;
    }
  }
  if (!sheet) return;

  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return;

  var updates = [];
  for (var r = 1; r < data.length; r++) {
    var qp = Number(data[r][3]);
    var qd = Number(data[r][4]);
    if (!isNaN(qp) && qp > 0 && !isNaN(qd)) {
      updates.push([Math.round((qd / qp) * 1000000)]);
    } else {
      updates.push([data[r][2] || ""]);
    }
  }

  sheet.getRange(2, 3, updates.length, 1).setValues(updates);
  SpreadsheetApp.getActiveSpreadsheet().toast('Successfully recalculated all DPPM values!', 'Quality Dashboard', 3);
}
