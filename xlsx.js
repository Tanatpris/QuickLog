/* =========================================================
   QuickSlipXLSX — Zero-dependency Pure-JS Excel (.xlsx) Builder
   100% Offline-capable (STORE ZIP + OOXML with styled sheets,
   live Excel formulas + cached values, Thai UTF-8 safe)
   ========================================================= */

(function (global) {
  'use strict';

  const encoder = new TextEncoder();

  /* ==================== CRC32 + Uncompressed ZIP ==================== */

  const CRC_TABLE = (function () {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) {
        c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      }
      table[i] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function createZipBlob(files) {
    // files: Array<{ name: string, content: string | Uint8Array }>
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    const now = new Date();
    const dosTime =
      ((now.getHours() & 0x1f) << 11) |
      ((now.getMinutes() & 0x3f) << 5) |
      ((now.getSeconds() >> 1) & 0x1f);
    const dosDate =
      (((Math.max(1980, now.getFullYear()) - 1980) & 0x7f) << 9) |
      (((now.getMonth() + 1) & 0x0f) << 5) |
      (now.getDate() & 0x1f);

    for (const file of files) {
      const nameBytes = encoder.encode(file.name);
      const dataBytes = typeof file.content === 'string' ? encoder.encode(file.content) : file.content;
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local file header (30 bytes + name)
      const localHeader = new ArrayBuffer(30 + nameBytes.length);
      const lv = new DataView(localHeader);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);          // version needed
      lv.setUint16(6, 0x0800, true);      // UTF-8 filename flag
      lv.setUint16(8, 0, true);           // compression = STORE (0)
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      new Uint8Array(localHeader, 30).set(nameBytes);

      localParts.push(new Uint8Array(localHeader), dataBytes);

      // Central directory header (46 bytes + name)
      const centralHeader = new ArrayBuffer(46 + nameBytes.length);
      const cv = new DataView(centralHeader);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      new Uint8Array(centralHeader, 46).set(nameBytes);

      centralParts.push(new Uint8Array(centralHeader));
      offset += 30 + nameBytes.length + size;
    }

    let centralSize = 0;
    for (const part of centralParts) centralSize += part.length;

    const eocd = new ArrayBuffer(22);
    const ev = new DataView(eocd);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    return new Blob([...localParts, ...centralParts, new Uint8Array(eocd)], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
  }

  /* ==================== XML Helpers ==================== */

  function xmlEscape(val) {
    return String(val == null ? '' : val)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function colLetter(index1Based) {
    let n = index1Based;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function cellRef(col, row) {
    return colLetter(col) + row;
  }

  function makeStrCell(col, row, text, styleIdx) {
    const s = styleIdx != null ? ` s="${styleIdx}"` : '';
    return `<c r="${cellRef(col, row)}" t="inlineStr"${s}><is><t>${xmlEscape(text)}</t></is></c>`;
  }

  function makeNumCell(col, row, num, styleIdx) {
    const s = styleIdx != null ? ` s="${styleIdx}"` : '';
    const safe = Number.isFinite(Number(num)) ? Number(num) : 0;
    return `<c r="${cellRef(col, row)}"${s}><v>${safe}</v></c>`;
  }

  function makeFormulaCell(col, row, formula, cachedNum, styleIdx) {
    const s = styleIdx != null ? ` s="${styleIdx}"` : '';
    const safe = Number.isFinite(Number(cachedNum)) ? Number(cachedNum) : 0;
    return `<c r="${cellRef(col, row)}"${s}><f>${xmlEscape(formula)}</f><v>${safe}</v></c>`;
  }

  function buildWorksheetXml(rowsMap, colWidths, merges) {
    // rowsMap: Map<rowNum, Array<{ col, xml }>>
    const colsXml = colWidths
      .map((w, idx) => `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`)
      .join('');

    const sortedRowNums = Array.from(rowsMap.keys()).sort((a, b) => a - b);
    const sheetDataXml = sortedRowNums
      .map((r) => {
        const cells = rowsMap.get(r).slice().sort((a, b) => a.col - b.col);
        const cellsXml = cells.map((c) => c.xml).join('');
        return `<row r="${r}">${cellsXml}</row>`;
      })
      .join('');

    const mergeXml =
      merges && merges.length > 0
        ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>`
        : '';

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<cols>${colsXml}</cols>` +
      `<sheetData>${sheetDataXml}</sheetData>` +
      mergeXml +
      '</worksheet>'
    );
  }

  function addCell(rowsMap, row, col, xml) {
    if (!rowsMap.has(row)) rowsMap.set(row, []);
    rowsMap.get(row).push({ col, xml });
  }

  /* ==================== Stylesheet (styles.xml) ====================
     Style indices (cellXfs):
     0: Normal text
     1: Title banner (bold 13pt white on blue #1D4ED8)
     2: Section header - Income (bold white on green #059669)
     3: Section header - Expense (bold white on rose #E11D48)
     4: Section header - Neutral/Summary (bold white on slate #1E293B)
     5: Table sub-header (bold dark on light gray #E2E8F0, thin border)
     6: Data cell text (thin border)
     7: Data cell currency (#,##0.00, right-align, thin border)
     8: Total row label (bold on #F1F5F9, thin border)
     9: Total row currency - Income (bold green #,##0.00 on #D1FAE5, border)
    10: Total row currency - Expense (bold red #,##0.00 on #FFE4E6, border)
    11: Total row currency - Net/Summary (bold blue #,##0.00 on #DBEAFE, border)
    12: Subtle meta text (muted gray)
    13: Data cell integer (#,##0, right-align, thin border)
     ================================================================= */

  function buildStylesXml() {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<numFmts count="2">' +
        '<numFmt numFmtId="164" formatCode="#,##0.00"/>' +
        '<numFmt numFmtId="165" formatCode="#,##0"/>' +
      '</numFmts>' +
      '<fonts count="7">' +
        '<font><sz val="11"/><name val="Calibri"/></font>' +                                                      // 0 normal
        '<font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +                             // 1 title
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +                             // 2 header white bold
        '<font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>' +                             // 3 dark bold
        '<font><b/><sz val="11"/><color rgb="FF047857"/><name val="Calibri"/></font>' +                             // 4 green bold
        '<font><b/><sz val="11"/><color rgb="FFBE123C"/><name val="Calibri"/></font>' +                             // 5 red bold
        '<font><b/><sz val="11"/><color rgb="FF1D4ED8"/><name val="Calibri"/></font>' +                             // 6 blue bold
      '</fonts>' +
      '<fills count="10">' +
        '<fill><patternFill patternType="none"/></fill>' +                                                          // 0
        '<fill><patternFill patternType="gray125"/></fill>' +                                                       // 1
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1D4ED8"/></patternFill></fill>' +                   // 2 blue
        '<fill><patternFill patternType="solid"><fgColor rgb="FF059669"/></patternFill></fill>' +                   // 3 green
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE11D48"/></patternFill></fill>' +                   // 4 rose
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/></patternFill></fill>' +                   // 5 slate
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>' +                   // 6 light gray
        '<fill><patternFill patternType="solid"><fgColor rgb="FFD1FAE5"/></patternFill></fill>' +                   // 7 soft green
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFE4E6"/></patternFill></fill>' +                   // 8 soft rose
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/></patternFill></fill>' +                   // 9 soft blue
      '</fills>' +
      '<borders count="2">' +
        '<border><left/><right/><top/><bottom/><diagonal/></border>' +                                              // 0 none
        '<border>' +                                                                                                // 1 thin
          '<left style="thin"><color rgb="FFCBD5E1"/></left>' +
          '<right style="thin"><color rgb="FFCBD5E1"/></right>' +
          '<top style="thin"><color rgb="FFCBD5E1"/></top>' +
          '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>' +
          '<diagonal/>' +
        '</border>' +
      '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="14">' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +                                                                                     // 0
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>' +    // 1
        '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 2
        '<xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 3
        '<xf numFmtId="0" fontId="2" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 4
        '<xf numFmtId="0" fontId="3" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 5
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>' +                                                                     // 6
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right"/></xf>' + // 7
        '<xf numFmtId="0" fontId="3" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>' +                                         // 8
        '<xf numFmtId="164" fontId="4" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right"/></xf>' + // 9
        '<xf numFmtId="164" fontId="5" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right"/></xf>' + // 10
        '<xf numFmtId="164" fontId="6" fillId="9" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right"/></xf>' + // 11
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +                                                                                     // 12
        '<xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right"/></xf>' + // 13
      '</cellXfs>' +
      '</styleSheet>'
    );
  }

  /* ==================== Date/Time Formatting ==================== */

  function fmtDate(ts) {
    return new Date(ts).toLocaleDateString('th-TH', { year: 'numeric', month: '2-digit', day: '2-digit' });
  }

  function fmtTime(ts) {
    return new Date(ts).toLocaleTimeString('th-TH', { hour: '2-digit', minute: '2-digit', hour12: false });
  }

  /* ==================== Sheet Builders ==================== */

  function buildLedgerSheet(items, isIncome) {
    const rows = new Map();
    const headerStyle = isIncome ? 2 : 3;
    const totalStyle = isIncome ? 9 : 10;
    const title = isIncome ? 'รายการรายรับทั้งหมด' : 'รายการรายจ่ายทั้งหมด';

    addCell(rows, 1, 1, makeStrCell(1, 1, title, headerStyle));
    for (let c = 2; c <= 7; c++) addCell(rows, 1, c, makeStrCell(c, 1, '', headerStyle));

    const headers = ['วันที่', 'เวลา', 'หมวดหมู่', 'รายละเอียด / โน้ต', 'สถานะ', 'สลิป', 'จำนวนเงิน (บาท)'];
    headers.forEach((h, i) => addCell(rows, 2, i + 1, makeStrCell(i + 1, 2, h, 5)));

    let sum = 0;
    items.forEach((e, idx) => {
      const r = idx + 3;
      const amt = e.pendingAmount || e.amount == null ? 0 : Number(e.amount) || 0;
      sum += amt;
      addCell(rows, r, 1, makeStrCell(1, r, fmtDate(e.createdAt), 6));
      addCell(rows, r, 2, makeStrCell(2, r, fmtTime(e.createdAt), 6));
      addCell(rows, r, 3, makeStrCell(3, r, e.category || '-', 6));
      addCell(rows, r, 4, makeStrCell(4, r, e.note || '-', 6));
      addCell(rows, r, 5, makeStrCell(5, r, e.pendingAmount ? 'รอใส่ยอด' : 'สมบูรณ์', 6));
      addCell(rows, r, 6, makeStrCell(6, r, e.slipDataUrl ? 'มีสลิป' : '-', 6));
      addCell(rows, r, 7, makeNumCell(7, r, Math.round(amt * 100) / 100, 7));
    });

    const totalRow = items.length + 3;
    addCell(rows, totalRow, 1, makeStrCell(1, totalRow, isIncome ? 'รวมรายรับทั้งหมด' : 'รวมรายจ่ายทั้งหมด', 8));
    for (let c = 2; c <= 6; c++) addCell(rows, totalRow, c, makeStrCell(c, totalRow, '', 8));

    const roundedSum = Math.round(sum * 100) / 100;
    if (items.length > 0) {
      addCell(rows, totalRow, 7, makeFormulaCell(7, totalRow, `SUM(G3:G${items.length + 2})`, roundedSum, totalStyle));
    } else {
      addCell(rows, totalRow, 7, makeNumCell(7, totalRow, 0, totalStyle));
    }

    return {
      xml: buildWorksheetXml(rows, [14, 10, 16, 30, 13, 10, 18], ['A1:G1']),
      totalRow,
      totalSum: roundedSum
    };
  }

  function buildDebtsSheet(debts) {
    const rows = new Map();
    addCell(rows, 1, 1, makeStrCell(1, 1, 'รายการหนี้ค้างชำระ & เงินรอรับคืน', 4));
    for (let c = 2; c <= 8; c++) addCell(rows, 1, c, makeStrCell(c, 1, '', 4));

    const headers = ['ฝั่งรายการ', 'ชื่อรายการ', 'ยอดทั้งหมด', 'ชำระแล้ว', 'คงเหลือ', 'วันครบกำหนด', 'สถานะ', 'โน้ต'];
    headers.forEach((h, i) => addCell(rows, 2, i + 1, makeStrCell(i + 1, 2, h, 5)));

    let sumTotal = 0;
    let sumPaid = 0;
    let sumRem = 0;

    debts.forEach((d, idx) => {
      const r = idx + 3;
      const total = Number(d.totalAmount) || 0;
      const paid = Number(d.paidAmount) || 0;
      const rem = Math.max(0, Math.round((total - paid) * 100) / 100);
      sumTotal += total;
      sumPaid += paid;
      sumRem += rem;

      addCell(rows, r, 1, makeStrCell(1, r, d.direction === 'owed' ? 'เขาค้างเรา' : 'เราต้องจ่าย', 6));
      addCell(rows, r, 2, makeStrCell(2, r, d.title || '-', 6));
      addCell(rows, r, 3, makeNumCell(3, r, total, 7));
      addCell(rows, r, 4, makeNumCell(4, r, paid, 7));
      addCell(rows, r, 5, makeFormulaCell(5, r, `MAX(0,C${r}-D${r})`, rem, 7));
      addCell(rows, r, 6, makeStrCell(6, r, d.dueDate || '-', 6));
      addCell(rows, r, 7, makeStrCell(7, r, rem <= 0 ? 'ชำระครบแล้ว' : 'ค้างชำระ', 6));
      addCell(rows, r, 8, makeStrCell(8, r, d.note || '-', 6));
    });

    const totalRow = debts.length + 3;
    addCell(rows, totalRow, 1, makeStrCell(1, totalRow, 'รวมทั้งหมด', 8));
    addCell(rows, totalRow, 2, makeStrCell(2, totalRow, '', 8));
    if (debts.length > 0) {
      const last = debts.length + 2;
      addCell(rows, totalRow, 3, makeFormulaCell(3, totalRow, `SUM(C3:C${last})`, Math.round(sumTotal * 100) / 100, 11));
      addCell(rows, totalRow, 4, makeFormulaCell(4, totalRow, `SUM(D3:D${last})`, Math.round(sumPaid * 100) / 100, 9));
      addCell(rows, totalRow, 5, makeFormulaCell(5, totalRow, `SUM(E3:E${last})`, Math.round(sumRem * 100) / 100, 10));
    } else {
      addCell(rows, totalRow, 3, makeNumCell(3, totalRow, 0, 11));
      addCell(rows, totalRow, 4, makeNumCell(4, totalRow, 0, 9));
      addCell(rows, totalRow, 5, makeNumCell(5, totalRow, 0, 10));
    }
    for (let c = 6; c <= 8; c++) addCell(rows, totalRow, c, makeStrCell(c, totalRow, '', 8));

    return buildWorksheetXml(rows, [14, 24, 16, 16, 16, 14, 14, 24], ['A1:H1']);
  }

  function buildSummarySheet(incomes, expenses, debts, incMeta, expMeta) {
    const rows = new Map();
    const merges = ['A1:I1', 'A3:D3', 'A9:D9', 'F9:I9'];

    const nowText =
      new Date().toLocaleDateString('th-TH', { day: 'numeric', month: 'short', year: 'numeric' }) +
      ' ' +
      fmtTime(Date.now()) +
      ' น.';

    // Title
    addCell(rows, 1, 1, makeStrCell(1, 1, 'สรุปรายรับ-รายจ่าย (จดไว / QuickLog)', 1));
    for (let c = 2; c <= 9; c++) addCell(rows, 1, c, makeStrCell(c, 1, '', 1));
    addCell(rows, 2, 1, makeStrCell(1, 2, 'ส่งออกเมื่อ: ' + nowText, 12));

    // Top Summary Table (Rows 3-7, Cols A-D)
    addCell(rows, 3, 1, makeStrCell(1, 3, 'สรุปยอดรวมทั้งหมด', 4));
    for (let c = 2; c <= 4; c++) addCell(rows, 3, c, makeStrCell(c, 3, '', 4));

    addCell(rows, 4, 1, makeStrCell(1, 4, 'หัวข้อ', 5));
    addCell(rows, 4, 2, makeStrCell(2, 4, 'จำนวนรายการ', 5));
    addCell(rows, 4, 3, makeStrCell(3, 4, 'ยอดรวม (บาท)', 5));
    addCell(rows, 4, 4, makeStrCell(4, 4, 'หมายเหตุ', 5));

    const net = Math.round((incMeta.totalSum - expMeta.totalSum) * 100) / 100;

    // Row 5: Income Total
    addCell(rows, 5, 1, makeStrCell(1, 5, 'รวมรายรับทั้งหมด', 8));
    addCell(rows, 5, 2, makeNumCell(2, 5, incomes.length, 13));
    addCell(rows, 5, 3, makeFormulaCell(3, 5, `'รายรับ'!G${incMeta.totalRow}`, incMeta.totalSum, 9));
    addCell(rows, 5, 4, makeStrCell(4, 5, 'ดึงจากชีต รายรับ', 6));

    // Row 6: Expense Total
    addCell(rows, 6, 1, makeStrCell(1, 6, 'รวมรายจ่ายทั้งหมด', 8));
    addCell(rows, 6, 2, makeNumCell(2, 6, expenses.length, 13));
    addCell(rows, 6, 3, makeFormulaCell(3, 6, `'รายจ่าย'!G${expMeta.totalRow}`, expMeta.totalSum, 10));
    addCell(rows, 6, 4, makeStrCell(4, 6, 'ดึงจากชีต รายจ่าย', 6));

    // Row 7: Net Total
    addCell(rows, 7, 1, makeStrCell(1, 7, 'ยอดรวมสุทธิ (รายรับ - รายจ่าย)', 8));
    addCell(rows, 7, 2, makeNumCell(2, 7, incomes.length + expenses.length, 13));
    addCell(rows, 7, 3, makeFormulaCell(3, 7, 'C5-C6', net, 11));
    addCell(rows, 7, 4, makeStrCell(4, 7, net >= 0 ? 'คงเหลือเป็นบวก' : 'รายจ่ายมากกว่ารายรับ', 6));

    // Debt mini-summary on the right (Cols F-I, Rows 3-6)
    let debtOweRem = 0;
    let debtOwedRem = 0;
    let debtOweCnt = 0;
    let debtOwedCnt = 0;
    for (const d of debts) {
      const rem = Math.max(0, Math.round(((d.totalAmount || 0) - (d.paidAmount || 0)) * 100) / 100);
      if (rem > 0) {
        if (d.direction === 'owed') {
          debtOwedRem += rem;
          debtOwedCnt++;
        } else {
          debtOweRem += rem;
          debtOweCnt++;
        }
      }
    }
    merges.push('F3:I3');
    addCell(rows, 3, 6, makeStrCell(6, 3, 'สรุปหนี้ค้างชำระคงเหลือ', 4));
    for (let c = 7; c <= 9; c++) addCell(rows, 3, c, makeStrCell(c, 3, '', 4));
    addCell(rows, 4, 6, makeStrCell(6, 4, 'ประเภทหนี้', 5));
    addCell(rows, 4, 7, makeStrCell(7, 4, 'รายการค้าง', 5));
    addCell(rows, 4, 8, makeStrCell(8, 4, 'คงเหลือ (บาท)', 5));
    addCell(rows, 4, 9, makeStrCell(9, 4, 'สถานะ', 5));

    addCell(rows, 5, 6, makeStrCell(6, 5, 'เราต้องจ่าย (ค้างเขา)', 8));
    addCell(rows, 5, 7, makeNumCell(7, 5, debtOweCnt, 13));
    addCell(rows, 5, 8, makeNumCell(8, 5, Math.round(debtOweRem * 100) / 100, 10));
    addCell(rows, 5, 9, makeStrCell(9, 5, debtOweCnt > 0 ? 'รอชำระ' : 'ไม่มีค้าง', 6));

    addCell(rows, 6, 6, makeStrCell(6, 6, 'รอรับคืน (เขาค้างเรา)', 8));
    addCell(rows, 6, 7, makeNumCell(7, 6, debtOwedCnt, 13));
    addCell(rows, 6, 8, makeNumCell(8, 6, Math.round(debtOwedRem * 100) / 100, 9));
    addCell(rows, 6, 9, makeStrCell(9, 6, debtOwedCnt > 0 ? 'รอรับคืน' : 'ไม่มีค้าง', 6));

    // Side-by-Side Split Section (Starts Row 9: Cols A-D = Income, Col E = spacer, Cols F-I = Expense)
    addCell(rows, 9, 1, makeStrCell(1, 9, 'ฝั่งรายรับ (Income)', 2));
    for (let c = 2; c <= 4; c++) addCell(rows, 9, c, makeStrCell(c, 9, '', 2));

    addCell(rows, 9, 6, makeStrCell(6, 9, 'ฝั่งรายจ่าย (Expense)', 3));
    for (let c = 7; c <= 9; c++) addCell(rows, 9, c, makeStrCell(c, 9, '', 3));

    const sideHeaders = ['วันที่', 'หมวดหมู่', 'รายละเอียด', 'จำนวนเงิน'];
    sideHeaders.forEach((h, i) => {
      addCell(rows, 10, i + 1, makeStrCell(i + 1, 10, h, 5));
      addCell(rows, 10, i + 6, makeStrCell(i + 6, 10, h, 5));
    });

    const maxLen = Math.max(incomes.length, expenses.length, 1);
    for (let i = 0; i < maxLen; i++) {
      const r = 11 + i;
      const inc = incomes[i];
      const exp = expenses[i];

      if (inc) {
        const amt = inc.pendingAmount || inc.amount == null ? 0 : Number(inc.amount) || 0;
        addCell(rows, r, 1, makeStrCell(1, r, fmtDate(inc.createdAt), 6));
        addCell(rows, r, 2, makeStrCell(2, r, inc.category || '-', 6));
        addCell(rows, r, 3, makeStrCell(3, r, inc.note || (inc.pendingAmount ? 'สลิปรอใส่ยอด' : '-'), 6));
        addCell(rows, r, 4, makeNumCell(4, r, Math.round(amt * 100) / 100, 7));
      } else {
        for (let c = 1; c <= 4; c++) addCell(rows, r, c, makeStrCell(c, r, '', 6));
      }

      if (exp) {
        const amt = exp.pendingAmount || exp.amount == null ? 0 : Number(exp.amount) || 0;
        addCell(rows, r, 6, makeStrCell(6, r, fmtDate(exp.createdAt), 6));
        addCell(rows, r, 7, makeStrCell(7, r, exp.category || '-', 6));
        addCell(rows, r, 8, makeStrCell(8, r, exp.note || (exp.pendingAmount ? 'สลิปรอใส่ยอด' : '-'), 6));
        addCell(rows, r, 9, makeNumCell(9, r, Math.round(amt * 100) / 100, 7));
      } else {
        for (let c = 6; c <= 9; c++) addCell(rows, r, c, makeStrCell(c, r, '', 6));
      }
    }

    const sideTotalRow = 11 + maxLen;
    addCell(rows, sideTotalRow, 1, makeStrCell(1, sideTotalRow, 'รวมฝั่งรายรับ', 8));
    addCell(rows, sideTotalRow, 2, makeStrCell(2, sideTotalRow, '', 8));
    addCell(rows, sideTotalRow, 3, makeStrCell(3, sideTotalRow, '', 8));
    addCell(
      rows,
      sideTotalRow,
      4,
      incomes.length > 0
        ? makeFormulaCell(4, sideTotalRow, `SUM(D11:D${10 + maxLen})`, incMeta.totalSum, 9)
        : makeNumCell(4, sideTotalRow, 0, 9)
    );

    addCell(rows, sideTotalRow, 6, makeStrCell(6, sideTotalRow, 'รวมฝั่งรายจ่าย', 8));
    addCell(rows, sideTotalRow, 7, makeStrCell(7, sideTotalRow, '', 8));
    addCell(rows, sideTotalRow, 8, makeStrCell(8, sideTotalRow, '', 8));
    addCell(
      rows,
      sideTotalRow,
      9,
      expenses.length > 0
        ? makeFormulaCell(9, sideTotalRow, `SUM(I11:I${10 + maxLen})`, expMeta.totalSum, 10)
        : makeNumCell(9, sideTotalRow, 0, 10)
    );

    return buildWorksheetXml(rows, [16, 15, 24, 16, 4, 16, 15, 24, 16], merges);
  }

  /* ==================== Public Entry Point ==================== */

  function buildExcelBlob(entries, debts) {
    const allEntries = (entries || []).slice().sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
    const allDebts = (debts || []).slice();

    const incomes = allEntries.filter((e) => e.type === 'income');
    const expenses = allEntries.filter((e) => e.type !== 'income');

    const incMeta = buildLedgerSheet(incomes, true);
    const expMeta = buildLedgerSheet(expenses, false);
    const summaryXml = buildSummarySheet(incomes, expenses, allDebts, incMeta, expMeta);
    const debtsXml = buildDebtsSheet(allDebts);

    const contentTypes =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>';

    const rootRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    const workbook =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets>' +
          '<sheet name="สรุปภาพรวม" sheetId="1" r:id="rId1"/>' +
          '<sheet name="รายรับ" sheetId="2" r:id="rId2"/>' +
          '<sheet name="รายจ่าย" sheetId="3" r:id="rId3"/>' +
          '<sheet name="หนี้ค้างชำระ" sheetId="4" r:id="rId4"/>' +
        '</sheets>' +
      '</workbook>';

    const workbookRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>' +
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>' +
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    return createZipBlob([
      { name: '[Content_Types].xml', content: contentTypes },
      { name: '_rels/.rels', content: rootRels },
      { name: 'xl/workbook.xml', content: workbook },
      { name: 'xl/_rels/workbook.xml.rels', content: workbookRels },
      { name: 'xl/styles.xml', content: buildStylesXml() },
      { name: 'xl/worksheets/sheet1.xml', content: summaryXml },
      { name: 'xl/worksheets/sheet2.xml', content: incMeta.xml },
      { name: 'xl/worksheets/sheet3.xml', content: expMeta.xml },
      { name: 'xl/worksheets/sheet4.xml', content: debtsXml }
    ]);
  }

  global.QuickSlipXLSX = {
    buildExcelBlob
  };
})(window);
