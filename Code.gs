/**
 * DiGi HuB — Complete Google Apps Script Backend (v13.3 - Two-Way Config Sync Edition)
 * Supports:
 *  - doGet: Fetch all bills (with optional phone filter)
 *  - doPost: Add Bill, Update Bill, Mark Paid, Delete Bill, Sync Services,
 *            Sync Payment Sources, Version Update, & Google Drive 30-Day Backup
 *  - All new dates formatted strictly in Asia/Kolkata (IST) in Column B
 */

const SHEET_NAME = 'Bills';
const CONFIG_SHEET_NAME = 'Config';
const DEFAULT_DRIVE_FOLDER_ID = '1CRa0qaDPuv4R3TPMXrW4s9bHy_wGOqTk';

function getOrCreateSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

function formatISTDate_(dateObj) {
  return Utilities.formatDate(dateObj || new Date(), 'Asia/Kolkata', 'dd/MM/yyyy, hh:mm:ss a');
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const headers = [
      'Bill No', 'Date', 'ISO Date', 'Customer Name', 'Service Type',
      'Phone Number', 'Consumer Number', 'Bill Amount', 'Service Charge',
      'Total Amount', 'Status', 'Paid Date', 'Payment Category', 'Payment Source'
    ];
    const sheet = getOrCreateSheet_(ss, SHEET_NAME, headers);
    const data = sheet.getDataRange().getValues();
    const phoneFilter = (e && e.parameter && e.parameter.phone)
      ? String(e.parameter.phone).replace(/\D/g, '').slice(-10)
      : '';

    const bills = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0] && !row[6]) continue;
      const phoneStr = String(row[5] || '').replace(/\D/g, '').slice(-10);
      if (phoneFilter && phoneStr !== phoneFilter) continue;

      let dateStr = row[1];
      if (dateStr instanceof Date) {
        dateStr = formatISTDate_(dateStr);
      } else {
        dateStr = String(dateStr || '');
      }

      bills.push({
        billNo: String(row[0] || ''),
        date: dateStr,
        isoDate: String(row[2] || ''),
        customerName: String(row[3] || ''),
        serviceType: String(row[4] || ''),
        phoneNumber: String(row[5] || ''),
        consumerNumber: String(row[6] || ''),
        billAmount: Number(row[7] || 0),
        serviceCharge: Number(row[8] || 0),
        totalAmount: Number(row[9] || 0),
        status: String(row[10] || 'Pending'),
        paidDate: String(row[11] || ''),
        paymentCategory: String(row[12] || ''),
        paymentSource: String(row[13] || '')
      });
    }

    let latestServices = null;
    let latestPaymentSources = null;
    let latestDefaultSelection = null;

    const cfgSheet = ss.getSheetByName(CONFIG_SHEET_NAME);
    if (cfgSheet) {
      const cfgData = cfgSheet.getDataRange().getValues();
      for (let i = 1; i < cfgData.length; i++) {
        const key = String(cfgData[i][0] || '').trim();
        const valRaw = cfgData[i][1];
        if (!key || !valRaw) continue;
        try {
          const parsed = JSON.parse(String(valRaw));
          if (key === 'syncServices' && Array.isArray(parsed.services) && parsed.services.length) {
            latestServices = parsed.services;
          } else if (key === 'syncPaymentSources' && parsed.paymentSources && typeof parsed.paymentSources === 'object') {
            latestPaymentSources = parsed.paymentSources;
            if (parsed.defaultSelection) latestDefaultSelection = parsed.defaultSelection;
          }
        } catch (parseErr) {}
      }
    }

    return jsonResponse_({
      status: 'success',
      bills: bills,
      records: bills,
      services: latestServices,
      paymentSources: latestPaymentSources,
      defaultSelection: latestDefaultSelection
    });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const action = payload.action || 'add';

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const headers = [
      'Bill No', 'Date', 'ISO Date', 'Customer Name', 'Service Type',
      'Phone Number', 'Consumer Number', 'Bill Amount', 'Service Charge',
      'Total Amount', 'Status', 'Paid Date', 'Payment Category', 'Payment Source'
    ];
    const sheet = getOrCreateSheet_(ss, SHEET_NAME, headers);

    if (action === 'driveBackup') {
      return handleDriveBackup_(payload);
    }

    if (action === 'syncServices' || action === 'syncPaymentSources' || action === 'versionUpdate') {
      const cfgSheet = getOrCreateSheet_(ss, CONFIG_SHEET_NAME, ['Key', 'Value', 'Updated At']);
      const cfgData = cfgSheet.getDataRange().getValues();
      let existingRow = -1;
      for (let i = cfgData.length - 1; i >= 1; i--) {
        if (String(cfgData[i][0] || '').trim() === action) {
          existingRow = i + 1;
          break;
        }
      }
      const rowData = [action, JSON.stringify(payload), formatISTDate_(new Date())];
      if (existingRow > 1) {
        cfgSheet.getRange(existingRow, 1, 1, 3).setValues([rowData]);
      } else {
        cfgSheet.appendRow(rowData);
      }
      return jsonResponse_({ status: 'success', action: action });
    }

    const data = sheet.getDataRange().getValues();
    let targetRow = -1;
    if (payload.billNo) {
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(payload.billNo)) {
          targetRow = i + 1;
          break;
        }
      }
    }

    if (action === 'delete') {
      if (targetRow > 1) sheet.deleteRow(targetRow);
      return jsonResponse_({ status: 'success', deleted: payload.billNo });
    }

    if (action === 'markPaid') {
      if (targetRow > 1) {
        sheet.getRange(targetRow, 11, 1, 4).setValues([[
          'Paid',
          payload.paidDate || formatISTDate_(new Date()),
          payload.paymentCategory || '',
          payload.paymentSource || ''
        ]]);
      }
      return jsonResponse_({ status: 'success', billNo: payload.billNo });
    }

    if (action === 'update' && targetRow > 1) {
      sheet.getRange(targetRow, 4, 1, 7).setValues([[
        payload.customerName || '',
        payload.serviceType || '',
        payload.phoneNumber || '',
        payload.consumerNumber || '',
        Number(payload.billAmount || 0),
        Number(payload.serviceCharge || 0),
        Number(payload.totalAmount || 0)
      ]]);
      return jsonResponse_({ status: 'success', updated: payload.billNo });
    }

    const rowValues = [
      payload.billNo || ('DG-' + Math.floor(1000 + Math.random() * 9000)),
      payload.date || formatISTDate_(new Date()),
      payload.isoDate || new Date().toISOString(),
      payload.customerName || '',
      payload.serviceType || '',
      payload.phoneNumber || '',
      payload.consumerNumber || '',
      Number(payload.billAmount || 0),
      Number(payload.serviceCharge || 0),
      Number(payload.totalAmount || 0),
      payload.status || 'Pending',
      payload.paidDate || '',
      payload.paymentCategory || '',
      payload.paymentSource || ''
    ];

    if (targetRow > 1) {
      sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    return jsonResponse_({ status: 'success', billNo: rowValues[0] });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  }
}

function handleDriveBackup_(payload) {
  const folderId = payload.folderId || DEFAULT_DRIVE_FOLDER_ID;
  const folder = DriveApp.getFolderById(folderId);
  const mainName = payload.mainFileName || 'DiGi_HuB_Main_Backup.json';
  const dailyName = payload.dailyFileName || ('DiGi_HuB_Backup_' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd') + '.json');
  const retentionDays = Number(payload.retentionDays || 30);
  const content = payload.data || '{}';

  const existingMain = folder.getFilesByName(mainName);
  while (existingMain.hasNext()) {
    existingMain.next().setTrashed(true);
  }
  folder.createFile(mainName, content, MimeType.PLAIN_TEXT);

  const existingDaily = folder.getFilesByName(dailyName);
  while (existingDaily.hasNext()) {
    existingDaily.next().setTrashed(true);
  }
  folder.createFile(dailyName, content, MimeType.PLAIN_TEXT);

  const cutoffMs = Date.now() - retentionDays * 24 * 60 * 60 * 1000;
  const allFiles = folder.getFiles();
  while (allFiles.hasNext()) {
    const file = allFiles.next();
    const fname = file.getName();
    if (fname.indexOf('DiGi_HuB_Backup_') === 0 && file.getLastUpdated().getTime() < cutoffMs) {
      file.setTrashed(true);
    }
  }

  return jsonResponse_({ status: 'success', backedUp: true, mainName: mainName, dailyName: dailyName });
}
