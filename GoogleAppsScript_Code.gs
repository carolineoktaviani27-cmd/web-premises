/**
 * ============================================================================
 * GOOGLE APPS SCRIPT — DATABASE & BUKTI FOTO PREMISES BSN (72 CHECKLIST)
 * ============================================================================
 * Cara Pasang (1x Setup / Update):
 * 1. Buka Google Spreadsheet Anda -> menu "Extensions" (Ekstensi) -> "Apps Script".
 * 2. Hapus kode lama, lalu tempel seluruh isi file ini ke editor Apps Script.
 * 3. (Opsional) Jika ingin folder Drive tertentu, isi DRIVE_FOLDER_ID di bawah.
 *    Jika dibiarkan kosong (''), script otomatis membuat folder:
 *    "BSN Premises - Bukti Foto Temuan" beserta subfolder per nama cabang.
 * 4. Klik "Save" (ikon disket), lalu klik "Deploy" -> "Manage deployments" ->
 *    Edit -> Version: "New version" -> "Deploy" (atau "New deployment" jika baru).
 * 5. Pastikan Type: "Web app":
 *    - Execute as    : Me (Akun Google Anda)
 *    - Who has access: Anyone (Siapa saja)  <-- WAJIB agar HTML bisa menyimpan
 * 6. Salin URL Web App yang berakhiran "/exec" ke menu "Sync Cloud" di HTML.
 * ============================================================================
 */

// Kosongkan ('') jika script dipasang langsung di dalam Spreadsheet target (Extensions -> Apps Script)
const SPREADSHEET_ID = '';

// Kosongkan ('') agar folder "BSN Premises - Bukti Foto Temuan" dibuat otomatis di Google Drive
const DRIVE_FOLDER_ID = '';

const ROOT_FOLDER_NAME = 'BSN Premises - Bukti Foto Temuan';
const SUMMARY_SHEET_NAME = 'Rekap_Semua_Cabang';
const NOTES_SHEET_NAME = 'Catatan_Premises';

// ============================================================================
// HTTP ENDPOINTS (POST & GET)
// ============================================================================

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);

    const rawBody = (e && e.postData && e.postData.contents)
      ? e.postData.contents
      : (e && e.parameter && e.parameter.payload) ? e.parameter.payload : '';

    if (!rawBody) {
      return jsonResponse({ status: 'error', message: 'Payload kosong tidak diterima oleh server.' });
    }

    const payload = JSON.parse(rawBody);
    const action = String(payload.action || 'save').trim().toLowerCase();
    const branchName = String(payload.branchName || payload.branch || '').trim();
    const branchId = String(payload.branchId || '').trim();
    const date = String(payload.date || '').trim();
    const month = String(payload.month || '').trim();
    const week = String(payload.week || '').trim();

    if (!branchName || !month || !week) {
      return jsonResponse({
        status: 'error',
        message: 'Data wajib (Cabang, Bulan, Week) tidak lengkap.'
      });
    }

    const ss = getTargetSpreadsheet();

    // Hapus data minggu tertentu jika action === 'delete'
    if (action === 'delete') {
      const deletedInfo = deletePeriodData(ss, branchName, month, week);
      SpreadsheetApp.flush();
      return jsonResponse({
        status: 'ok',
        message: 'Data ' + branchName + ' (' + month + ' - ' + week + ') berhasil dihapus dari Spreadsheet.',
        deletedSummaryRows: deletedInfo.summaryDeleted,
        deletedBranchRows: deletedInfo.branchDeleted
      });
    }

    const observer = String(payload.observer !== undefined ? payload.observer : (payload.auditor || '')).trim() || '-';
    const source = String(payload.source || 'Kunjungan Langsung').trim();
    const score = Number(payload.score !== undefined ? payload.score : 100);

    const rawItems = Array.isArray(payload.findings)
      ? payload.findings
      : Array.isArray(payload.items)
        ? payload.items
        : [];

    // Filter hanya item yang menjadi temuan (Tidak Ada, Kotor, atau Rusak)
    const findings = rawItems.filter(function (it) {
      return it && (it.availability === 'Tidak Ada' || it.clean === 'Kotor' || it.condition === 'Rusak');
    });

    const dirtyCount = Number(
      payload.dirtyCount !== undefined
        ? payload.dirtyCount
        : findings.filter(function (it) { return it.availability !== 'Tidak Ada' && it.clean === 'Kotor'; }).length
    );
    const damagedCount = Number(
      payload.damagedCount !== undefined
        ? payload.damagedCount
        : findings.filter(function (it) { return it.availability !== 'Tidak Ada' && it.condition === 'Rusak'; }).length
    );
    const missingCount = Number(
      payload.missingCount !== undefined
        ? payload.missingCount
        : findings.filter(function (it) { return it.availability === 'Tidak Ada'; }).length
    );
    const issueCount = Number(
      payload.issueCount !== undefined ? payload.issueCount : findings.length
    );

    const branchFolder = getOrCreateBranchFolder(branchName);

    // 1. Upload foto base64 ke Google Drive & simpan URL hasil upload
    const photoUrls = {};
    let uploadedPhotos = 0;

    const processedFindings = findings.map(function (item, idx) {
      const itemId = String(item.id || ('ITEM_' + (idx + 1)));
      const rawPhoto = String(item.photo || '').trim();
      let driveInfo = { viewUrl: '', previewUrl: '', sheetImageUrl: '' };

      try {
        if (rawPhoto.indexOf('data:image/') === 0) {
          driveInfo = uploadBase64ImageToDrive(
            branchFolder,
            rawPhoto,
            buildPhotoFileName(branchName, month, week, itemId, item.name)
          );
          if (driveInfo.previewUrl) {
            photoUrls[itemId] = driveInfo.previewUrl;
            uploadedPhotos++;
          }
        } else if (rawPhoto.indexOf('http') === 0) {
          const existingId = extractDriveFileId(rawPhoto);
          if (existingId) {
            driveInfo = buildDriveUrls(existingId);
          } else {
            driveInfo = { viewUrl: rawPhoto, previewUrl: rawPhoto, sheetImageUrl: rawPhoto };
          }
          photoUrls[itemId] = driveInfo.previewUrl;
        }
      } catch (imgErr) {
        // Jangan gagalkan simpan data jika upload 1 foto bermasalah
      }

      const availability = item.availability === 'Tidak Ada' ? 'Tidak Ada' : 'Ada';
      const clean = availability === 'Tidak Ada' ? 'Bersih' : String(item.clean || 'Bersih');
      const condition = availability === 'Tidak Ada' ? 'Tidak Rusak' : String(item.condition || 'Tidak Rusak');

      return {
        id: itemId,
        category: String(item.category || '-'),
        name: String(item.name || '-'),
        availability: availability,
        clean: clean,
        condition: condition,
        findingLabel: formatFindingStatusLabel(availability, clean, condition),
        note: String(item.note || '-'),
        followUp: String(item.followUp || 'Belum Diperbaiki'),
        viewUrl: driveInfo.viewUrl,
        previewUrl: driveInfo.previewUrl,
        sheetImageUrl: driveInfo.sheetImageUrl
      };
    });

    // 2. Pastikan tab Rekap_Semua_Cabang dan tab Cabang tersedia & rapi
    const summarySheet = getOrCreateSummarySheet(ss);
    const branchSheet = getOrCreateBranchSheet(ss, branchName);

    // Bersihkan Sheet1 / Lembar1 bawaan yang masih kosong
    cleanupDefaultEmptySheet(ss);

    // 3. Simpan temuan ke tab cabang masing-masing
    writeBranchFindingsTable(branchSheet, {
      branchName: branchName,
      date: date,
      month: month,
      week: week,
      observer: observer,
      source: source,
      score: score,
      findings: processedFindings
    });

    // 4. Update baris rekap di tab Rekap_Semua_Cabang
    upsertSummaryRow(ss, summarySheet, branchSheet, {
      recordId: String(payload.recordId || ('REC-' + Date.now())),
      branchId: branchId,
      branchName: branchName,
      date: date,
      month: month,
      week: week,
      observer: observer,
      source: source,
      score: score,
      issueCount: issueCount,
      dirtyCount: dirtyCount,
      damagedCount: damagedCount,
      missingCount: missingCount,
      findings: processedFindings
    });

    // 5. Simpan catatan tambahan (Area, Poin, Foto) ke tab Catatan_Premises
    const rawNotes = Array.isArray(payload.notes) ? payload.notes : [];
    saveBranchNotes(ss, branchFolder, branchName, month, week, rawNotes);

    SpreadsheetApp.flush();

    return jsonResponse({
      status: 'ok',
      message: 'Berhasil disimpan ke tab "' + branchSheet.getName() + '".',
      branch: branchName,
      sheetName: branchSheet.getName(),
      savedFindings: processedFindings.length,
      uploadedPhotos: uploadedPhotos,
      photoUrls: photoUrls
    });
  } catch (err) {
    return jsonResponse({
      status: 'error',
      message: err && err.message ? err.message : String(err)
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (e2) {}
  }
}

function doGet(e) {
  try {
    const ss = getTargetSpreadsheet();

    if (e && e.parameter && e.parameter.action === 'ping') {
      return jsonResponse({
        status: 'ok',
        message: 'Terhubung ke Spreadsheet "' + ss.getName() + '".',
        spreadsheetName: ss.getName()
      });
    }

    const summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
    if (!summarySheet || summarySheet.getLastRow() < 2) {
      return jsonResponse({ status: 'ok', count: 0, records: [] });
    }

    const lastRow = summarySheet.getLastRow();
    const lastCol = Math.max(15, summarySheet.getLastColumn());
    const headerRow = summarySheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
      return String(h || '').trim().toLowerCase();
    });
    const isNewSummaryLayout = headerRow.indexOf('sumber observasi') !== -1 || lastCol >= 17;

    const summaryValues = summarySheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    const branchRowsCache = {};
    const notesMap = readAllNotesMap(ss);
    const records = [];

    for (var i = 0; i < summaryValues.length; i++) {
      var row = summaryValues[i];
      var branchName = String(row[2] || '').trim();
      if (!branchName) continue;

      var recordId = String(row[1] || ('CLOUD-' + (i + 1)));
      var date = formatCellDate(row[3]);
      var month = formatCellMonth(row[4]);
      var week = String(row[5] || '').trim();
      var rawObserver = String(row[6] || '').trim();
      var observer = rawObserver === '-' ? '' : rawObserver;

      var source = 'Kunjungan Langsung';
      var score, issueCount, dirtyCount, damagedCount, missingCount;

      if (isNewSummaryLayout) {
        source = String(row[7] || 'Kunjungan Langsung').trim();
        score = Number(row[8] || 0);
        issueCount = Number(row[9] || 0);
        dirtyCount = Number(row[10] || 0);
        damagedCount = Number(row[11] || 0);
        missingCount = Number(row[12] || 0);
      } else {
        score = Number(row[7] || 0);
        issueCount = Number(row[8] || 0);
        dirtyCount = Number(row[9] || 0);
        damagedCount = Number(row[10] || 0);
        missingCount = 0;
      }

      if (!branchRowsCache[branchName]) {
        branchRowsCache[branchName] = readBranchFindings(ss, branchName);
      }

      var allBranchFindings = branchRowsCache[branchName];
      var periodFindings = allBranchFindings.filter(function (f) {
        return f.month === month && f.week === week;
      });
      var noteKey = branchName + '||' + month + '||' + week;
      var periodNotes = notesMap[noteKey] || [];

      records.push({
        id: recordId,
        branchName: branchName,
        date: date,
        month: month,
        week: week,
        observer: observer,
        auditor: observer,
        source: source,
        score: score,
        issueCount: issueCount,
        dirtyCount: dirtyCount,
        damagedCount: damagedCount,
        missingCount: missingCount,
        findings: periodFindings,
        notes: periodNotes
      });
    }

    return jsonResponse({
      status: 'ok',
      count: records.length,
      records: records
    });
  } catch (err) {
    return jsonResponse({
      status: 'error',
      message: err && err.message ? err.message : String(err)
    });
  }
}

// ============================================================================
// DELETE HELPER
// ============================================================================

function deletePeriodData(ss, branchName, month, week) {
  let summaryDeleted = 0;
  let branchDeleted = 0;

  const summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (summarySheet && summarySheet.getLastRow() >= 2) {
    const lastRow = summarySheet.getLastRow();
    const values = summarySheet.getRange(2, 1, lastRow - 1, 6).getValues();
    for (var r = values.length - 1; r >= 0; r--) {
      var bName = String(values[r][2] || '').trim();
      var bMonth = formatCellMonth(values[r][4]);
      var bWeek = String(values[r][5] || '').trim();
      if (bName === branchName && bMonth === month && bWeek === week) {
        summarySheet.deleteRow(r + 2);
        summaryDeleted++;
      }
    }
    renumberColumnA(summarySheet, 2);
  }

  const branchSheet = ss.getSheetByName(sanitizeSheetName(branchName));
  if (branchSheet && branchSheet.getLastRow() > 4) {
    const lastBranchRow = branchSheet.getLastRow();
    const bValues = branchSheet.getRange(5, 1, lastBranchRow - 4, 3).getValues();
    for (var br = bValues.length - 1; br >= 0; br--) {
      var rMonth = formatCellMonth(bValues[br][1]);
      var rWeek = String(bValues[br][2] || '').trim();
      if (rMonth === month && rWeek === week) {
        branchSheet.deleteRow(5 + br);
        branchDeleted++;
      }
    }
    renumberColumnA(branchSheet, 5);
  }

  return { summaryDeleted: summaryDeleted, branchDeleted: branchDeleted };
}

function renumberColumnA(sheet, startRow) {
  const lastRow = sheet.getLastRow();
  if (lastRow < startRow) return;
  const count = lastRow - startRow + 1;
  const nums = [];
  for (var n = 1; n <= count; n++) {
    nums.push([n]);
  }
  sheet.getRange(startRow, 1, count, 1).setValues(nums);
}

// ============================================================================
// SPREADSHEET SETUP & FORMATTING
// ============================================================================

function getTargetSpreadsheet() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(SPREADSHEET_ID.trim());
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('Spreadsheet tidak ditemukan. Pasang script lewat Extensions -> Apps Script dari Google Sheet atau isi SPREADSHEET_ID.');
  }
  return active;
}

function getOrCreateSummarySheet(ss) {
  let sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  const headers = [
    'No',
    'ID Penilaian',
    'Nama Cabang',
    'Tanggal Input',
    'Bulan',
    'Week',
    'Observer',
    'Sumber Observasi',
    'Skor (%)',
    'Total Temuan',
    'Temuan Kotor',
    'Temuan Rusak',
    'Temuan Tidak Ada',
    'Status Kepatuhan',
    'Ringkasan Temuan',
    'Tab Cabang',
    'Terakhir Sync'
  ];
  const widths = [48, 140, 210, 105, 90, 80, 150, 145, 85, 95, 95, 95, 110, 145, 340, 115, 145];

  if (!sheet) {
    sheet = ss.insertSheet(SUMMARY_SHEET_NAME, 0);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow(sheet.getRange(1, 1, 1, headers.length));
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 34);
    for (var c = 0; c < widths.length; c++) {
      sheet.setColumnWidth(c + 1, widths[c]);
    }
    sheet.getRange(1, 1, 1, headers.length).createFilter();
  } else {
    // Sinkronkan header jika sebelumnya menggunakan layout lama (15 kolom)
    const currentLastCol = sheet.getLastColumn();
    const firstHeaderCol7 = currentLastCol >= 7 ? String(sheet.getRange(1, 7).getValue() || '').trim() : '';
    const firstHeaderCol8 = currentLastCol >= 8 ? String(sheet.getRange(1, 8).getValue() || '').trim() : '';
    if (currentLastCol < headers.length || firstHeaderCol8 !== 'Sumber Observasi' || firstHeaderCol7 !== 'Observer') {
      // Jika sudah ada baris data lama di layout 15 kolom, reset header ke 17 kolom dan rapikan tab link
      if (currentLastCol === 15 && sheet.getLastRow() >= 2 && firstHeaderCol8 === 'Skor (%)') {
        // Sisipkan kolom Sumber Observasi di col 8 dan Temuan Tidak Ada di col 13 agar data lama tidak bergeser
        sheet.insertColumnAfter(7);
        sheet.insertColumnAfter(12);
      }
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      styleHeaderRow(sheet.getRange(1, 1, 1, headers.length));
      sheet.setFrozenRows(1);
      sheet.setRowHeight(1, 34);
      for (var cw = 0; cw < widths.length; cw++) {
        sheet.setColumnWidth(cw + 1, widths[cw]);
      }
    }
  }
  return sheet;
}

function getOrCreateBranchSheet(ss, branchName) {
  const safeName = sanitizeSheetName(branchName);
  let sheet = ss.getSheetByName(safeName);

  const headers = [
    'No',
    'Periode Bulan',
    'Week',
    'Tanggal Input',
    'Skor (%)',
    'Observer',
    'Sumber Observasi',
    'Area / Kategori',
    'Item Checklist',
    'Status Temuan',
    'Keterangan Temuan',
    'Status Tindak Lanjut',
    'Preview Foto',
    'Bukti Google Drive'
  ];
  const widths = [45, 100, 80, 105, 80, 145, 140, 185, 240, 125, 290, 140, 140, 145];

  if (!sheet) {
    sheet = ss.insertSheet(safeName);

    // Banner Judul Cabang (Row 1 - 2)
    sheet.getRange(1, 1, 1, headers.length).merge()
      .setValue('DATABASE PENILAIAN & TEMUAN PREMISES — ' + branchName.toUpperCase())
      .setBackground('#006747')
      .setFontColor('#FFFFFF')
      .setFontFamily('Arial')
      .setFontSize(12)
      .setFontWeight('bold')
      .setVerticalAlignment('middle')
      .setHorizontalAlignment('left');
    sheet.setRowHeight(1, 34);

    sheet.getRange(2, 1, 1, headers.length).merge()
      .setValue('Bank Syariah Nasional • Seluruh temuan cabang tersimpan terpusat dan rapi di tab ini beserta bukti foto Google Drive')
      .setBackground('#ECFDF5')
      .setFontColor('#065F46')
      .setFontFamily('Arial')
      .setFontSize(9)
      .setFontStyle('italic')
      .setVerticalAlignment('middle')
      .setHorizontalAlignment('left');
    sheet.setRowHeight(2, 22);

    sheet.setRowHeight(3, 8);

    // Header Tabel (Row 4)
    const headerRange = sheet.getRange(4, 1, 1, headers.length);
    headerRange.setValues([headers]);
    styleHeaderRow(headerRange);
    sheet.setRowHeight(4, 34);
    sheet.setFrozenRows(4);

    for (var c = 0; c < widths.length; c++) {
      sheet.setColumnWidth(c + 1, widths[c]);
    }
  } else {
    // Jika sheet dibuat versi lama (kolom 7 = Area / Kategori), pastikan header dan lebar kolom terupdate rapi
    const col7Val = String(sheet.getRange(4, 7).getValue() || '').trim();
    if (col7Val !== 'Sumber Observasi') {
      if (col7Val === 'Area / Kategori' && sheet.getLastRow() > 4) {
        // Migrasi ringan: isi Sumber Observasi & gabung Status Temuan untuk baris lama tidak perlu merusak data
        sheet.insertColumnAfter(6); // Col 7 jadi Sumber Observasi
        // Gabung Col 10 & Col 11 lama menjadi Col 10 (Status Temuan) dengan menghapus kolom berlebih setelah update header
        const maxR = sheet.getLastRow();
        for (var rr = 5; rr <= maxR; rr++) {
          sheet.getRange(rr, 7).setValue('Kunjungan Langsung');
          var oldClean = String(sheet.getRange(rr, 10).getValue() || '').trim();
          var oldCond = String(sheet.getRange(rr, 11).getValue() || '').trim();
          sheet.getRange(rr, 10).setValue(formatFindingStatusLabel('Ada', oldClean, oldCond) || 'Optimal');
        }
        sheet.deleteColumn(11);
      }
      sheet.getRange(4, 1, 1, headers.length).setValues([headers]);
      styleHeaderRow(sheet.getRange(4, 1, 1, headers.length));
      for (var wIdx = 0; wIdx < widths.length; wIdx++) {
        sheet.setColumnWidth(wIdx + 1, widths[wIdx]);
      }
    }
  }
  return sheet;
}

function writeBranchFindingsTable(sheet, data) {
  const COL_COUNT = 14;
  const HEADER_ROW = 4;

  // Hapus baris lama untuk periode Bulan + Week yang sama agar tidak dobel/terpisah
  const lastRow = sheet.getLastRow();
  if (lastRow > HEADER_ROW) {
    const existing = sheet.getRange(HEADER_ROW + 1, 1, lastRow - HEADER_ROW, 3).getValues();
    for (var r = existing.length - 1; r >= 0; r--) {
      var rowMonth = formatCellMonth(existing[r][1]);
      var rowWeek = String(existing[r][2] || '').trim();
      if (rowMonth === data.month && rowWeek === data.week) {
        sheet.deleteRow(HEADER_ROW + 1 + r);
      }
    }
  }

  // Siapkan baris baru (semua temuan cabang untuk periode ini berkumpul berurutan)
  const rowsToInsert = [];
  if (data.findings.length === 0) {
    rowsToInsert.push({
      values: [
        1,
        data.month,
        data.week,
        data.date,
        data.score,
        data.observer,
        data.source,
        'Seluruh Area (72 Item)',
        'NIHIL TEMUAN — Standar Premises Optimal (100%)',
        'Optimal',
        'Seluruh 72 item checklist memenuhi standar ketersediaan, kebersihan, dan kondisi fisik.',
        'Optimal',
        '-',
        '-'
      ],
      sheetImageUrl: '',
      viewUrl: '',
      isZeroFinding: true
    });
  } else {
    data.findings.forEach(function (f, idx) {
      rowsToInsert.push({
        values: [
          idx + 1,
          data.month,
          data.week,
          data.date,
          data.score,
          data.observer,
          data.source,
          f.category,
          f.name,
          f.findingLabel,
          f.note || '-',
          f.followUp || 'Belum Diperbaiki',
          f.sheetImageUrl ? '' : 'Tidak ada foto',
          f.viewUrl ? '' : 'Tidak ada foto'
        ],
        sheetImageUrl: f.sheetImageUrl,
        viewUrl: f.viewUrl,
        isZeroFinding: false
      });
    });
  }

  const startRow = Math.max(HEADER_ROW + 1, sheet.getLastRow() + 1);
  const rawValues = rowsToInsert.map(function (r) { return r.values; });
  sheet.getRange(startRow, 2, rawValues.length, 1).setNumberFormat('@');
  sheet.getRange(startRow, 4, rawValues.length, 1).setNumberFormat('@');
  const targetRange = sheet.getRange(startRow, 1, rawValues.length, COL_COUNT);
  targetRange.setValues(rawValues);

  // Format sel, warna status, formula gambar/link Drive, dan border rapi
  const bgBase = '#FFFFFF';
  for (var i = 0; i < rowsToInsert.length; i++) {
    var rowNum = startRow + i;
    var item = rowsToInsert[i];
    var rowRange = sheet.getRange(rowNum, 1, 1, COL_COUNT);

    rowRange
      .setBackground(item.isZeroFinding ? '#F0FDF4' : (i % 2 === 0 ? bgBase : '#F8FAFC'))
      .setFontFamily('Arial')
      .setFontSize(9.5)
      .setFontColor('#0F172A')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);

    // Alignment per kolom
    sheet.getRange(rowNum, 1, 1, 5).setHorizontalAlignment('center');
    sheet.getRange(rowNum, 2).setNumberFormat('@');
    sheet.getRange(rowNum, 4).setNumberFormat('@');
    sheet.getRange(rowNum, 5).setNumberFormat('0.0"%"').setFontWeight('bold');
    sheet.getRange(rowNum, 6, 1, 4).setHorizontalAlignment('left').setWrap(true);
    sheet.getRange(rowNum, 7).setHorizontalAlignment('center');
    sheet.getRange(rowNum, 10).setHorizontalAlignment('center').setFontWeight('bold');
    sheet.getRange(rowNum, 11).setHorizontalAlignment('left').setWrap(true);
    sheet.getRange(rowNum, 12, 1, 3).setHorizontalAlignment('center');

    // Warna badge Skor
    styleScoreCell(sheet.getRange(rowNum, 5), data.score);

    if (item.isZeroFinding) {
      sheet.getRange(rowNum, 9).setFontWeight('bold').setFontColor('#047857');
      sheet.getRange(rowNum, 10).setBackground('#DCFCE7').setFontColor('#15803D');
      sheet.getRange(rowNum, 12).setBackground('#DCFCE7').setFontColor('#15803D').setFontWeight('bold');
      sheet.setRowHeight(rowNum, 32);
    } else {
      // Warna Status Temuan (1 status bersih: Tidak Ada / Kotor / Rusak)
      var statusVal = item.values[9];
      if (statusVal === 'Tidak Ada') {
        sheet.getRange(rowNum, 10).setBackground('#F3E8FF').setFontColor('#7E22CE');
      } else if (statusVal.indexOf('Kotor') !== -1 && statusVal.indexOf('Rusak') !== -1) {
        sheet.getRange(rowNum, 10).setBackground('#FEE2E2').setFontColor('#991B1B');
      } else if (statusVal === 'Kotor') {
        sheet.getRange(rowNum, 10).setBackground('#FEE2E2').setFontColor('#B91C1C');
      } else {
        sheet.getRange(rowNum, 10).setBackground('#FEF3C7').setFontColor('#B45309');
      }

      // Warna Status Tindak Lanjut
      var fuVal = item.values[11];
      if (fuVal === 'Sudah Diperbaiki') {
        sheet.getRange(rowNum, 12).setBackground('#DCFCE7').setFontColor('#15803D').setFontWeight('bold');
      } else {
        sheet.getRange(rowNum, 12).setBackground('#FFE4E6').setFontColor('#BE123C').setFontWeight('bold');
      }

      // Preview (=IMAGE menggunakan uc?export=view&id=...) & Link Google Drive (pakai ; untuk locale Indonesia)
      if (item.sheetImageUrl) {
        sheet.getRange(rowNum, 13).setFormula('=IMAGE("' + item.sheetImageUrl + '"; 1)');
        sheet.setRowHeight(rowNum, 92);
      } else {
        sheet.getRange(rowNum, 13).setFontColor('#94A3B8');
        sheet.setRowHeight(rowNum, 32);
      }

      if (item.viewUrl) {
        sheet.getRange(rowNum, 14)
          .setFormula('=HYPERLINK("' + item.viewUrl + '"; "Buka Foto Drive")')
          .setFontColor('#0369A1')
          .setFontWeight('bold');
      } else {
        sheet.getRange(rowNum, 14).setFontColor('#94A3B8');
      }
    }
  }

  renumberColumnA(sheet, HEADER_ROW + 1);
}

function upsertSummaryRow(ss, summarySheet, branchSheet, data) {
  const COL_COUNT = 17;
  const lastRow = summarySheet.getLastRow();
  let targetRow = -1;

  if (lastRow >= 2) {
    const existing = summarySheet.getRange(2, 1, lastRow - 1, 6).getValues();
    for (var r = 0; r < existing.length; r++) {
      var bName = String(existing[r][2] || '').trim();
      var bMonth = formatCellMonth(existing[r][4]);
      var bWeek = String(existing[r][5] || '').trim();
      if (bName === data.branchName && bMonth === data.month && bWeek === data.week) {
        targetRow = r + 2;
        break;
      }
    }
  }

  if (targetRow === -1) {
    targetRow = Math.max(2, lastRow + 1);
  }

  const statusLabel = data.score >= 95
    ? 'Memenuhi Standar'
    : (data.score >= 90 ? 'Perlu Perhatian' : 'Kritis / Tindak Lanjut');

  const summaryText = data.findings.length === 0
    ? 'Nihil Temuan (Optimal 100%)'
    : data.findings.map(function (f) {
        return '• ' + f.name + ' (' + f.findingLabel + ')';
      }).join('\n');

  const syncTime = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd HH:mm');
  const rowNo = targetRow - 1;

  const rowValues = [[
    rowNo,
    data.recordId,
    data.branchName,
    data.date,
    data.month,
    data.week,
    data.observer,
    data.source,
    data.score,
    data.issueCount,
    data.dirtyCount,
    data.damagedCount,
    data.missingCount,
    statusLabel,
    summaryText,
    '',
    syncTime
  ]];

  summarySheet.getRange(targetRow, 4, 1, 3).setNumberFormat('@');
  const rowRange = summarySheet.getRange(targetRow, 1, 1, COL_COUNT);
  rowRange.setValues(rowValues)
    .setBackground(targetRow % 2 === 0 ? '#FFFFFF' : '#F8FAFC')
    .setFontFamily('Arial')
    .setFontSize(9.5)
    .setFontColor('#0F172A')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);

  summarySheet.getRange(targetRow, 1).setHorizontalAlignment('center');
  summarySheet.getRange(targetRow, 2).setHorizontalAlignment('left');
  summarySheet.getRange(targetRow, 3).setHorizontalAlignment('left').setFontWeight('bold');
  summarySheet.getRange(targetRow, 4, 1, 3).setHorizontalAlignment('center').setNumberFormat('@');
  summarySheet.getRange(targetRow, 7).setHorizontalAlignment('left');
  summarySheet.getRange(targetRow, 8).setHorizontalAlignment('center');
  summarySheet.getRange(targetRow, 9).setHorizontalAlignment('center').setNumberFormat('0.0"%"').setFontWeight('bold');
  summarySheet.getRange(targetRow, 10, 1, 4).setHorizontalAlignment('center');
  summarySheet.getRange(targetRow, 14).setHorizontalAlignment('center').setFontWeight('bold');
  summarySheet.getRange(targetRow, 15).setHorizontalAlignment('left').setWrap(true);

  // Gunakan URL Spreadsheet lengkap + #gid= agar link Tab Cabang tidak pernah error (pakai ; untuk locale Indonesia)
  const baseSpreadsheetUrl = ss.getUrl().split('#')[0];
  const branchTabUrl = baseSpreadsheetUrl + '#gid=' + branchSheet.getSheetId();
  summarySheet.getRange(targetRow, 16)
    .setFormula('=HYPERLINK("' + branchTabUrl + '"; "Buka Tab")')
    .setHorizontalAlignment('center')
    .setFontColor('#006747')
    .setFontWeight('bold');

  summarySheet.getRange(targetRow, 17).setHorizontalAlignment('center').setFontColor('#64748B');

  styleScoreCell(summarySheet.getRange(targetRow, 9), data.score);
  if (data.score >= 95) {
    summarySheet.getRange(targetRow, 14).setBackground('#DCFCE7').setFontColor('#15803D');
  } else if (data.score >= 90) {
    summarySheet.getRange(targetRow, 14).setBackground('#FEF3C7').setFontColor('#B45309');
  } else {
    summarySheet.getRange(targetRow, 14).setBackground('#FFE4E6').setFontColor('#BE123C');
  }

  const lineCount = Math.max(1, data.findings.length);
  summarySheet.setRowHeight(targetRow, Math.min(220, Math.max(30, lineCount * 18 + 10)));
}

function readBranchFindings(ss, branchName) {
  const sheet = ss.getSheetByName(sanitizeSheetName(branchName));
  if (!sheet || sheet.getLastRow() < 5) return [];

  const numRows = sheet.getLastRow() - 4;
  const colCount = Math.max(14, sheet.getLastColumn());
  const range = sheet.getRange(5, 1, numRows, colCount);
  const values = range.getValues();
  const formulas = range.getFormulas();
  const headerCol7 = String(sheet.getRange(4, 7).getValue() || '').trim();
  const isNewLayout = headerCol7 === 'Sumber Observasi';

  const out = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var fRow = formulas[i];

    var category, name, availability, clean, condition, note, followUp, fileId;

    if (isNewLayout) {
      category = String(row[7] || '').trim();
      name = String(row[8] || '').trim();
      var statusTemuan = String(row[9] || '').trim();

      if (!statusTemuan || statusTemuan === 'Optimal' || statusTemuan === 'NIHIL TEMUAN') {
        continue;
      }

      availability = statusTemuan.indexOf('Tidak Ada') !== -1 ? 'Tidak Ada' : 'Ada';
      clean = (availability === 'Ada' && statusTemuan.indexOf('Kotor') !== -1) ? 'Kotor' : 'Bersih';
      condition = (availability === 'Ada' && statusTemuan.indexOf('Rusak') !== -1) ? 'Rusak' : 'Tidak Rusak';
      note = String(row[10] || '').trim();
      followUp = String(row[11] || 'Belum Diperbaiki').trim();
      fileId = extractDriveFileId(fRow[13]) || extractDriveFileId(fRow[12]) || extractDriveFileId(String(row[13] || ''));
    } else {
      // Kompatibilitas mundur dengan sheet versi lama (14 kolom)
      clean = String(row[8] || 'Bersih').trim();
      condition = String(row[9] || 'Tidak Rusak').trim();
      availability = 'Ada';
      if (clean !== 'Kotor' && condition !== 'Rusak') {
        continue;
      }
      category = String(row[6] || '').trim();
      name = String(row[7] || '').trim();
      note = String(row[10] || '').trim();
      followUp = String(row[11] || 'Belum Diperbaiki').trim();
      fileId = extractDriveFileId(fRow[13]) || extractDriveFileId(fRow[12]) || extractDriveFileId(String(row[13] || ''));
    }

    var previewUrl = fileId ? ('https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1200') : '';

    out.push({
      month: formatCellMonth(row[1]),
      week: String(row[2] || '').trim(),
      category: category,
      name: name,
      availability: availability,
      clean: clean,
      condition: condition,
      note: note,
      followUp: followUp,
      photo: previewUrl
    });
  }
  return out;
}

function formatFindingStatusLabel(availability, clean, condition) {
  if (availability === 'Tidak Ada') return 'Tidak Ada';
  const tags = [];
  if (clean === 'Kotor') tags.push('Kotor');
  if (condition === 'Rusak') tags.push('Rusak');
  return tags.join(' & ');
}

function styleHeaderRow(range) {
  range
    .setBackground('#006747')
    .setFontColor('#FFFFFF')
    .setFontFamily('Arial')
    .setFontSize(9.5)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setBorder(true, true, true, true, true, true, '#004D35', SpreadsheetApp.BorderStyle.SOLID);
}

function styleScoreCell(cell, score) {
  if (score >= 95) {
    cell.setBackground('#DCFCE7').setFontColor('#15803D');
  } else if (score >= 90) {
    cell.setBackground('#FEF3C7').setFontColor('#B45309');
  } else {
    cell.setBackground('#FFE4E6').setFontColor('#BE123C');
  }
}

function cleanupDefaultEmptySheet(ss) {
  const defaultNames = ['Sheet1', 'Lembar1'];
  if (ss.getSheets().length <= 1) return;
  defaultNames.forEach(function (name) {
    const s = ss.getSheetByName(name);
    if (s && s.getLastRow() === 0 && s.getLastColumn() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(s);
    }
  });
}

// ============================================================================
// GOOGLE DRIVE UPLOAD HELPERS
// ============================================================================

function getOrCreateRootFolder() {
  if (DRIVE_FOLDER_ID && DRIVE_FOLDER_ID.trim() !== '') {
    return DriveApp.getFolderById(DRIVE_FOLDER_ID.trim());
  }
  const existing = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  if (existing.hasNext()) {
    return existing.next();
  }
  return DriveApp.createFolder(ROOT_FOLDER_NAME);
}

function getOrCreateBranchFolder(branchName) {
  const root = getOrCreateRootFolder();
  const folderName = sanitizeFileName(branchName);
  const existing = root.getFoldersByName(folderName);
  if (existing.hasNext()) {
    return existing.next();
  }
  return root.createFolder(folderName);
}

function buildDriveUrls(fileId) {
  return {
    viewUrl: 'https://drive.google.com/file/d/' + fileId + '/view',
    previewUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1200',
    sheetImageUrl: 'https://drive.google.com/uc?export=view&id=' + fileId
  };
}

function uploadBase64ImageToDrive(folder, dataUrl, fileName) {
  const match = dataUrl.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
  if (!match) {
    return { viewUrl: '', previewUrl: '', sheetImageUrl: '' };
  }

  const mimeType = match[1];
  const base64Data = match[2];
  const ext = mimeType.indexOf('png') !== -1 ? '.png' : '.jpg';
  const bytes = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(bytes, mimeType, fileName + ext);

  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (shareErr) {
    try {
      file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr2) {
      // Tetap lanjut jika kebijakan domain membatasi sharing
    }
  }

  return buildDriveUrls(file.getId());
}

// ============================================================================
// UTILITIES
// ============================================================================

function buildPhotoFileName(branchName, month, week, itemId, itemName) {
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyyMMdd_HHmmss');
  const shortItem = sanitizeFileName(String(itemName || itemId)).slice(0, 35);
  return sanitizeFileName(branchName) + '_' + month + '_' + week.replace(/\s+/g, '') + '_' + itemId + '_' + shortItem + '_' + stamp;
}

function sanitizeSheetName(name) {
  const cleaned = String(name || 'Cabang').replace(/[\\/?*\[\]:]/g, '-').trim();
  return cleaned.slice(0, 99) || 'Cabang';
}

function sanitizeFileName(name) {
  return String(name || 'file').replace(/[\\/:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim();
}

function extractDriveFileId(text) {
  if (!text) return '';
  const str = String(text);
  const m1 = str.match(/\/d\/([a-zA-Z0-9_-]{15,})/);
  if (m1) return m1[1];
  const m2 = str.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  if (m2) return m2[1];
  return '';
}

function formatCellDate(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
  }
  return String(val || '').trim();
}

function formatCellMonth(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM');
  }
  return String(val || '').trim();
}

function saveBranchNotes(ss, branchFolder, branchName, month, week, rawNotes) {
  let sheet = ss.getSheetByName(NOTES_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(NOTES_SHEET_NAME);
    const headers = ['Nama Cabang', 'Bulan', 'Week', 'Area', 'Poin Catatan', 'Foto Drive'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow(sheet.getRange(1, 1, 1, headers.length));
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 30);
  }

  // Hapus catatan lama untuk Cabang + Bulan + Week yang sama
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const existing = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
    for (var r = existing.length - 1; r >= 0; r--) {
      if (String(existing[r][0] || '').trim() === branchName &&
          formatCellMonth(existing[r][1]) === month &&
          String(existing[r][2] || '').trim() === week) {
        sheet.deleteRow(r + 2);
      }
    }
  }

  if (!rawNotes || rawNotes.length === 0) return;

  const rows = [];
  rawNotes.forEach(function (n, idx) {
    const point = String(n.point || '').trim();
    const rawPhoto = String(n.photo || '').trim();
    if (!point && !rawPhoto) return;

    let photoUrl = '';
    try {
      if (rawPhoto.indexOf('data:image/') === 0) {
        const driveInfo = uploadBase64ImageToDrive(
          branchFolder,
          rawPhoto,
          buildPhotoFileName(branchName, month, week, 'NOTE_' + (idx + 1), n.area || 'Catatan')
        );
        photoUrl = driveInfo.previewUrl || '';
      } else if (rawPhoto.indexOf('http') === 0) {
        photoUrl = rawPhoto;
      }
    } catch (e) {}

    rows.push([
      branchName,
      month,
      week,
      String(n.area || 'Umum / Lainnya'),
      point,
      photoUrl
    ]);
  });

  if (rows.length > 0) {
    const startRow = Math.max(2, sheet.getLastRow() + 1);
    sheet.getRange(startRow, 2, rows.length, 1).setNumberFormat('@');
    sheet.getRange(startRow, 1, rows.length, 6).setValues(rows);
  }
}

function readAllNotesMap(ss) {
  const map = {};
  const sheet = ss.getSheetByName(NOTES_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return map;

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var bName = String(row[0] || '').trim();
    var month = formatCellMonth(row[1]);
    var week = String(row[2] || '').trim();
    if (!bName || !month || !week) continue;
    var key = bName + '||' + month + '||' + week;
    if (!map[key]) map[key] = [];
    map[key].push({
      area: String(row[3] || 'Umum / Lainnya').trim(),
      point: String(row[4] || '').trim(),
      photo: String(row[5] || '').trim()
    });
  }
  return map;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
