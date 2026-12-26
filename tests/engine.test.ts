import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { degrees, PDFDocument, rgb, StandardFonts } from 'pdf-lib';
import { WorkbookEvaluator, formatCellValue } from '../src/lib/formulaEngine';
import {
  canAccessDocument,
  canApproveRole,
  canDeleteDocument,
  canEditDocument,
  mapHostIdentityToActor,
} from '../src/services/authBridge';
import {
  analyzeWriting,
  applySafeAutocorrect,
  computeReadability,
  DEFAULT_WRITING_PREFERENCES,
  formatProofreadingReportMarkdown,
} from '../src/lib/writingIntelligence';
import {
  CURRENCY_OPTIONS,
  hexToRgb01,
  PAPER_SIZE_LIST,
  resolveFontOption,
  resolvePaperDimensions,
} from '../src/data/officeStandards';
import {
  buildCoverPageHtml,
  buildWordArtHtml,
  computeDocStats,
  EQUATION_PRESETS,
  formatCitation,
  lookupSynonyms,
  PAGE_BORDER_STYLES,
  SHAPE_SNIPPETS,
  WORD_THEMES,
} from '../src/data/wpsExtras';
import { DEFAULT_WORD_PAGE_SETUP } from '../src/data/templates';
import {
  buildSearchablePdfBytes,
  cleanOcrText,
  computeOtsuThreshold,
  extractTablesFromOcrLines,
  ocrFinanceToWorkbook,
  ocrResultsToWordHtml,
  parseFinancialDocumentFromText,
  parseLetterFromText,
} from '../src/lib/ocrEngine';
import type { OfficeDocument, SheetData, WorkbookPayload } from '../src/types/office';

let passed = 0;
let failed = 0;

async function test(name: string, fn: () => void | Promise<void>) {
  try {
    await fn();
    passed += 1;
    console.log(`PASS  ${name}`);
  } catch (err) {
    failed += 1;
    console.error(`FAIL  ${name}`);
    console.error(err);
  }
}

function makeSheet(id: string, name: string, cells: Record<string, string>): SheetData {
  return {
    id,
    name,
    cells,
    styles: {},
    colWidths: {},
    freezeRow: 0,
    freezeCol: 0,
    comments: {},
    conditionalRules: [],
    validations: [],
    charts: [],
  };
}

async function run() {
  // ---------------------------------------------------------------------------
  // 1. CORTEXA Sheet Formula Engine (20+ assertions)
  // ---------------------------------------------------------------------------
  const s1 = makeSheet('s1', 'Budget', {
    A1: 'Dept', B1: 'Q1', C1: 'Q2', D1: 'Code',
    A2: 'Operations', B2: '100', C2: '150', D2: 'OP-1',
    A3: 'Finance', B3: '200', C3: '180', D3: 'FN-2',
    A4: 'Legal', B4: '50', C4: '70', D4: 'LG-3',
    A5: 'Operations', B5: '150', C5: '200', D5: 'OP-4',

    E1: '=SUM(B2:B5)',
    E2: '=AVERAGE(B2:B5)',
    E3: '=COUNT(B2:B5)',
    E4: '=MIN(B2:B5)',
    E5: '=MAX(B2:B5)',
    E6: '=MEDIAN(B2:B5)',
    E7: '=ROUND(AVERAGE(C2:C5), 1)',
    E8: '=IF(E1>400,"Over","OK")',
    E9: '=AND(B2=100, C2>100)',
    E10: '=OR(B4>100, C4=70)',
    E11: '=SUMIF(A2:A5,"Operations",B2:B5)',
    E12: '=COUNTIF(A2:A5,"Operations")',
    E13: '=VLOOKUP("Finance",A2:C5,3,FALSE)',
    E14: '=INDEX(B2:B5,MATCH("Legal",A2:A5,0))',
    E15: '=IFERROR(10/0,"Safe")',
    E16: '=10/0',
    E17: '=NO_SUCH_FN(1)',
    E18: '=VLOOKUP("Missing",A2:C5,2,FALSE)',
    E19: '=UPPER(TRIM("  cortexa  "))',
    E20: '=CONCAT(LEFT(D2,2),"-",RIGHT(D3,1))',
    E21: '=LEN(A3)',
    E22: '=ROUND(PMT(0.05/12, 12, -12000), 2)',
    E23: '=ROUND(NPV(0.1, 100, 100, 100), 2)',
    E24: '=SUM(DeptTotal)',
    E25: '=E26+1',
    E26: '=E25+1',
    E27: '=Summary!B2 + E1',
  });

  const s2 = makeSheet('s2', 'Summary', {
    A1: 'Carryover',
    B2: '50',
  });

  const wb: WorkbookPayload = {
    sheets: [s1, s2],
    activeSheetId: 's1',
    namedRanges: { DeptTotal: 'Budget!B2:B5' },
  };
  const ev = new WorkbookEvaluator(wb);

  await test('Formula: SUM, AVERAGE, COUNT, MIN, MAX, MEDIAN', () => {
    assert.equal(ev.evaluateCell(s1, 'E1'), 500);
    assert.equal(ev.evaluateCell(s1, 'E2'), 125);
    assert.equal(ev.evaluateCell(s1, 'E3'), 4);
    assert.equal(ev.evaluateCell(s1, 'E4'), 50);
    assert.equal(ev.evaluateCell(s1, 'E5'), 200);
    assert.equal(ev.evaluateCell(s1, 'E6'), 125);
    assert.equal(ev.evaluateCell(s1, 'E7'), 150);
  });

  await test('Formula: IF, AND, OR, SUMIF, COUNTIF', () => {
    assert.equal(ev.evaluateCell(s1, 'E8'), 'Over');
    assert.equal(ev.evaluateCell(s1, 'E9'), true);
    assert.equal(ev.evaluateCell(s1, 'E10'), true);
    assert.equal(ev.evaluateCell(s1, 'E11'), 250);
    assert.equal(ev.evaluateCell(s1, 'E12'), 2);
  });

  await test('Formula: VLOOKUP and INDEX/MATCH', () => {
    assert.equal(ev.evaluateCell(s1, 'E13'), 180);
    assert.equal(ev.evaluateCell(s1, 'E14'), 50);
  });

  await test('Formula: Error handling (IFERROR, #DIV/0!, #NAME?, #N/A, #CYCLE!)', () => {
    assert.equal(ev.evaluateCell(s1, 'E15'), 'Safe');
    assert.equal(ev.evaluateCell(s1, 'E16'), '#DIV/0!');
    assert.equal(ev.evaluateCell(s1, 'E17'), '#NAME?');
    assert.equal(ev.evaluateCell(s1, 'E18'), '#N/A');
    assert.equal(ev.evaluateCell(s1, 'E25'), '#CYCLE!');
  });

  await test('Formula: Text & Financial functions (UPPER/TRIM, CONCAT/LEFT/RIGHT, LEN, PMT, NPV)', () => {
    assert.equal(ev.evaluateCell(s1, 'E19'), 'CORTEXA');
    assert.equal(ev.evaluateCell(s1, 'E20'), 'OP-2');
    assert.equal(ev.evaluateCell(s1, 'E21'), 7);
    assert.equal(ev.evaluateCell(s1, 'E22'), 1027.29);
    assert.equal(ev.evaluateCell(s1, 'E23'), 248.69);
  });

  await test('Formula: Named ranges & cross-sheet references', () => {
    assert.equal(ev.evaluateCell(s1, 'E24'), 500);
    assert.equal(ev.evaluateCell(s1, 'E27'), 550);
  });

  await test('Cell number formatting (currency & percent)', () => {
    assert.ok(formatCellValue(1250.5, { format: 'currency_usd' }).includes('1,250.50'));
    assert.equal(formatCellValue(0.256, { format: 'percent' }), '25.60%');
    assert.equal(formatCellValue(0.256, { format: 'percent', decimals: 1 }), '25.6%');
  });

  // ---------------------------------------------------------------------------
  // 2. Spreadsheet XLSX / CSV Round-Trip
  // ---------------------------------------------------------------------------
  await test('XLSX multi-sheet export/re-import preserves sheets and formulas', () => {
    const outWb = XLSX.utils.book_new();
    const sheet1 = XLSX.utils.aoa_to_sheet([
      ['Item', 'Amount'],
      ['Server', 1000],
      ['Total', { f: 'SUM(B2:B2)', v: 1000 }],
    ]);
    XLSX.utils.book_append_sheet(outWb, sheet1, 'Budget');
    XLSX.utils.book_append_sheet(outWb, XLSX.utils.aoa_to_sheet([['Note'], ['FY2027']]), 'Notes');

    const buf = XLSX.write(outWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
    const reWb = XLSX.read(buf, { type: 'buffer' });
    assert.deepEqual(reWb.SheetNames, ['Budget', 'Notes']);
    assert.equal(reWb.Sheets['Budget']['B3']?.f, 'SUM(B2:B2)');
    assert.equal(reWb.Sheets['Notes']['A2']?.v, 'FY2027');
  });

  await test('CSV export flattens active worksheet cleanly', () => {
    const sheet = XLSX.utils.aoa_to_sheet([
      ['Dept', 'Budget'],
      ['Finance', 500],
      ['Legal', 250],
    ]);
    const csv = XLSX.utils.sheet_to_csv(sheet);
    assert.ok(csv.includes('Dept,Budget'));
    assert.ok(csv.includes('Finance,500'));
    assert.ok(csv.includes('Legal,250'));
  });

  // ---------------------------------------------------------------------------
  // 3. PDF Engine Binary Operations (pdf-lib)
  // ---------------------------------------------------------------------------
  await test('PDF create, merge, split, rotate, watermark integrity', async () => {
    const buildDoc = async (title: string) => {
      const d = await PDFDocument.create();
      d.setTitle(title);
      const font = await d.embedFont(StandardFonts.Helvetica);
      const page = d.addPage([595, 842]);
      page.drawText(title, { x: 50, y: 780, size: 16, font, color: rgb(0.1, 0.1, 0.2) });
      return d.save();
    };

    const aBytes = await buildDoc('CORTEXA Part A');
    const bBytes = await buildDoc('CORTEXA Part B');

    // Merge
    const merged = await PDFDocument.create();
    for (const srcBytes of [aBytes, bBytes]) {
      const src = await PDFDocument.load(srcBytes);
      const copied = await merged.copyPages(src, src.getPageIndices());
      copied.forEach((p) => merged.addPage(p));
    }
    const mergedBytes = await merged.save();
    const mergedCheck = await PDFDocument.load(mergedBytes);
    assert.equal(mergedCheck.getPageCount(), 2);

    // Split/Extract page 2
    const extracted = await PDFDocument.create();
    const [p2] = await extracted.copyPages(mergedCheck, [1]);
    extracted.addPage(p2);
    assert.equal(extracted.getPageCount(), 1);

    // Rotate + Watermark
    const rotPage = extracted.getPage(0);
    rotPage.setRotation(degrees(90));
    const bold = await extracted.embedFont(StandardFonts.HelveticaBold);
    rotPage.drawText('CONFIDENTIAL', { x: 100, y: 400, size: 36, font: bold, opacity: 0.3 });
    const finalBytes = await extracted.save();
    const finalDoc = await PDFDocument.load(finalBytes);
    assert.equal(finalDoc.getPage(0).getRotation().angle, 90);
  });

  // ---------------------------------------------------------------------------
  // 4. OpenDocument (.odt) ZIP/Manifest Packaging Integrity
  // ---------------------------------------------------------------------------
  await test('ODT ZIP packaging contains mimetype, manifest.xml, and content.xml', async () => {
    const zip = new JSZip();
    zip.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' });
    zip.file(
      'META-INF/manifest.xml',
      '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
    );
    zip.file(
      'content.xml',
      '<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><office:body><office:text><text:h text:outline-level="1">Policy Brief</text:h><text:p>Verified ODT body</text:p></office:text></office:body></office:document-content>',
    );

    const blob = await zip.generateAsync({ type: 'nodebuffer' });
    const parsed = await JSZip.loadAsync(blob);
    assert.equal(await parsed.file('mimetype')?.async('string'), 'application/vnd.oasis.opendocument.text');
    assert.ok(parsed.file('META-INF/manifest.xml'));
    const xml = await parsed.file('content.xml')?.async('string');
    assert.ok(xml?.includes('Policy Brief'));
    assert.ok(xml?.includes('Verified ODT body'));
  });

  // ---------------------------------------------------------------------------
  // 5. Single-Session Identity Bridge & RBAC Guards
  // ---------------------------------------------------------------------------
  await test('Identity bridge defaults to least privilege and enforces RBAC & tenant guards', () => {
    const staff = mapHostIdentityToActor({
      uid: 'u-staff',
      displayName: 'Staff Officer',
      email: 'staff@org.example',
      mode: 'firebase',
    });
    assert.equal(staff.role, 'staff');
    assert.equal(canApproveRole(staff.role), false);
    assert.equal(canApproveRole('executive'), true);
    assert.equal(canApproveRole('secretary'), true);
    assert.equal(canApproveRole('reviewer'), true);
    assert.equal(canApproveRole('admin'), true);
    assert.equal(canApproveRole('finance'), false);

    const sampleDoc: OfficeDocument = {
      id: 'doc-1',
      orgId: 'org-a',
      kind: 'word',
      title: 'Confidential Memo',
      referenceNumber: 'OMN/DOC/2026/1',
      department: 'Executive Office',
      moduleLink: 'Executive Desk',
      status: 'Draft',
      ownerId: 'u-owner',
      ownerName: 'Owner',
      updatedBy: 'u-owner',
      updatedByName: 'Owner',
      versionNumber: 1,
      isArchived: false,
      isLocked: false,
      bodyContent: '{}',
      retentionYears: 7,
      collaboratorIds: ['u-owner', 'u-collab'],
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    };

    const collab = mapHostIdentityToActor({
      uid: 'u-collab',
      displayName: 'Collaborator',
      email: 'collab@org.example',
      mode: 'firebase',
      role: 'reviewer',
    });
    const admin = mapHostIdentityToActor({
      uid: 'u-admin',
      displayName: 'Admin',
      email: 'admin@org.example',
      mode: 'firebase',
      role: 'admin',
    });

    // Unauthorised non-collaborator blocked from accessing or editing
    assert.equal(canAccessDocument(staff, 'org-a', sampleDoc), false);
    assert.equal(canEditDocument(staff, 'org-a', sampleDoc), false);
    // Cross-tenant orgId mismatch blocked even for admin
    assert.equal(canAccessDocument(admin, 'org-other', sampleDoc), false);
    // Collaborator allowed to read/edit unarchived doc, but not delete
    assert.equal(canAccessDocument(collab, 'org-a', sampleDoc), true);
    assert.equal(canEditDocument(collab, 'org-a', sampleDoc), true);
    assert.equal(canDeleteDocument(collab, 'org-a', sampleDoc), false);
    // Archived document locked against edits and deletion even for admin
    const archivedDoc: OfficeDocument = { ...sampleDoc, status: 'Archive', isArchived: true, isLocked: true };
    assert.equal(canEditDocument(admin, 'org-a', archivedDoc), false);
    assert.equal(canDeleteDocument(admin, 'org-a', archivedDoc), false);
  });

  // ---------------------------------------------------------------------------
  // 6. CORTEXA Writing Intelligence (Deterministic Local Rule-Based Engine)
  // ---------------------------------------------------------------------------
  await test('Writing Intelligence: spelling, repeated words, and grammar rules', () => {
    const sample =
      'The commitee will recieve the the depatment memo. Please comply to policy and discuss about a apple because we could of had there is many items.';
    const report = analyzeWriting(sample, { ...DEFAULT_WRITING_PREFERENCES, style: 'general' });
    assert.equal(report.engineLabel, 'Local Rule-Based Engine');
    const originals = report.issues.map((i) => i.original.toLowerCase());
    assert.ok(originals.includes('commitee'));
    assert.ok(originals.includes('recieve'));
    assert.ok(originals.includes('depatment'));
    assert.ok(report.issues.some((i) => i.category === 'repeated_word'));
    assert.ok(report.issues.some((i) => i.category === 'grammar' && /comply with/i.test(i.suggestion)));
    assert.ok(report.issues.some((i) => i.category === 'grammar' && /^discuss$/i.test(i.suggestion)));
    assert.ok(report.issues.some((i) => i.category === 'grammar' && /an apple/i.test(i.suggestion)));
    assert.ok(report.issues.some((i) => i.category === 'grammar' && /could have/i.test(i.suggestion)));
    assert.ok(report.issues.some((i) => i.category === 'grammar' && /there are many/i.test(i.suggestion)));
  });

  await test('Writing Intelligence: en-GB vs en-US variant consistency', () => {
    const gbReport = analyzeWriting('Our organization will finalize the budget.', {
      ...DEFAULT_WRITING_PREFERENCES,
      language: 'en-GB',
    });
    assert.ok(gbReport.issues.some((i) => i.category === 'consistency' && i.suggestion === 'organisation'));
    assert.ok(gbReport.issues.some((i) => i.category === 'consistency' && i.suggestion === 'finalise'));

    const usReport = analyzeWriting('Our organisation will finalise the budget.', {
      ...DEFAULT_WRITING_PREFERENCES,
      language: 'en-US',
    });
    assert.ok(usReport.issues.some((i) => i.category === 'consistency' && i.suggestion === 'organization'));
    assert.ok(usReport.issues.some((i) => i.category === 'consistency' && i.suggestion === 'finalize'));
  });

  await test('Writing Intelligence: wordiness, formal tone, and dictionary suppression', () => {
    const sample =
      "Due to the fact that we're gonna approve this, we can't delay. Our custom term depatmentx is approved.";
    const report = analyzeWriting(sample, {
      ...DEFAULT_WRITING_PREFERENCES,
      style: 'formal',
      orgDictionary: [...DEFAULT_WRITING_PREFERENCES.orgDictionary, 'depatmentx'],
    });
    assert.ok(report.issues.some((i) => i.category === 'wordiness' && /because/i.test(i.suggestion)));
    assert.ok(report.issues.some((i) => i.category === 'tone' && /going to/i.test(i.suggestion)));
    assert.ok(report.issues.some((i) => i.category === 'tone' && /cannot/i.test(i.suggestion)));
    assert.ok(!report.issues.some((i) => i.original.toLowerCase() === 'depatmentx'));
  });

  await test('Writing Intelligence: safe autocorrect protects acronyms and dictionary terms', () => {
    const prefs = {
      ...DEFAULT_WRITING_PREFERENCES,
      autocorrectEnabled: true,
      personalDictionary: ['recieve'],
      customAutocorrect: [{ from: 'omnt', to: 'Ominet', enabled: true }],
    };
    // Common typo corrected
    const res1 = applySafeAutocorrect('Please review the documnet ', prefs);
    assert.equal(res1.nextText, 'Please review the document ');
    assert.deepEqual(res1.corrected, { from: 'documnet', to: 'document' });
    // Dictionary term protected
    const res2 = applySafeAutocorrect('Should not alter recieve ', prefs);
    assert.equal(res2.corrected, undefined);
    // ALL-CAPS acronym protected
    const res3 = applySafeAutocorrect('Internal TEH ', prefs);
    assert.equal(res3.corrected, undefined);
    // Custom rule applied
    const res4 = applySafeAutocorrect('By omnt.', prefs);
    assert.equal(res4.nextText, 'By Ominet.');
  });

  await test('Writing Intelligence: readability, undefined acronyms, and markdown report', () => {
    const text = 'The QZTR committee met yesterday. It approved the budget schedule promptly.';
    const metrics = computeReadability(text);
    assert.ok(metrics.words >= 10);
    assert.equal(metrics.sentences, 2);
    assert.ok(metrics.fleschReadingEase >= 0 && metrics.fleschReadingEase <= 100);
    assert.ok(metrics.fleschKincaidGrade >= 0);

    const report = analyzeWriting(text, DEFAULT_WRITING_PREFERENCES);
    assert.ok(report.undefinedAcronyms.includes('QZTR'));
    const md = formatProofreadingReportMarkdown('Board Brief', report);
    assert.ok(md.includes('# Proofreading Report — Board Brief'));
    assert.ok(md.includes('Local Rule-Based Engine'));
    assert.ok(md.includes('QZTR'));
  });

  // ---------------------------------------------------------------------------
  // 7. EPUB 3.0 Archive Packaging Integrity
  // ---------------------------------------------------------------------------
  await test('EPUB 3.0 ZIP contains mimetype, container.xml, content.opf, nav.xhtml, chapter1.xhtml', async () => {
    const zip = new JSZip();
    zip.file('mimetype', 'application/epub+zip', { compression: 'STORE' });
    zip.file(
      'META-INF/container.xml',
      '<?xml version="1.0" encoding="UTF-8"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>',
    );
    zip.file(
      'OEBPS/content.opf',
      '<?xml version="1.0" encoding="UTF-8"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata><dc:title>Board Report</dc:title></metadata></package>',
    );
    zip.file(
      'OEBPS/nav.xhtml',
      '<?xml version="1.0" encoding="UTF-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head><title>Navigation</title></head><body><nav><h1>Board Report</h1></nav></body></html>',
    );
    zip.file(
      'OEBPS/chapter1.xhtml',
      '<?xml version="1.0" encoding="UTF-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head><title>Board Report</title></head><body><h1>Board Report</h1><p>Verified EPUB content.</p></body></html>',
    );

    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    const parsed = await JSZip.loadAsync(buf);
    assert.equal(await parsed.file('mimetype')?.async('string'), 'application/epub+zip');
    assert.ok(parsed.file('META-INF/container.xml'));
    assert.ok(parsed.file('OEBPS/content.opf'));
    assert.ok(parsed.file('OEBPS/nav.xhtml'));
    const chapter = await parsed.file('OEBPS/chapter1.xhtml')?.async('string');
    assert.ok(chapter?.includes('Verified EPUB content.'));
  });

  // ---------------------------------------------------------------------------
  // 8. Office Standards: Paper Sizes, Official Fonts, Color Helpers & Currencies
  // ---------------------------------------------------------------------------
  await test('Office standards: 8 paper sizes, landscape swap, font mapping & hexToRgb01', () => {
    assert.equal(PAPER_SIZE_LIST.length, 8);
    const a4p = resolvePaperDimensions('A4', 'portrait');
    const a4l = resolvePaperDimensions('A4', 'landscape');
    assert.equal(a4p.widthMm, 210);
    assert.equal(a4p.heightMm, 297);
    assert.equal(a4l.widthMm, 297);
    assert.equal(a4l.heightMm, 210);
    const legal = resolvePaperDimensions('Legal', 'portrait');
    assert.equal(legal.widthIn, 8.5);
    assert.equal(legal.heightIn, 14);

    assert.equal(resolveFontOption('Times New Roman').pdfFamily, 'TimesRoman');
    assert.equal(resolveFontOption('Constantia').pdfFamily, 'TimesRoman');
    assert.equal(resolveFontOption('Arial').pdfFamily, 'Helvetica');
    assert.equal(resolveFontOption('Calibri').pdfFamily, 'Helvetica');
    assert.equal(resolveFontOption('Courier New').pdfFamily, 'Courier');

    const rgbNavy = hexToRgb01('#170F42');
    assert.ok(Math.abs(rgbNavy[0] - 0x17 / 255) < 0.001);
    assert.ok(Math.abs(rgbNavy[1] - 0x0f / 255) < 0.001);
    assert.ok(Math.abs(rgbNavy[2] - 0x42 / 255) < 0.001);
  });

  await test('Multi-currency, scientific, and text number formatting across global symbols', () => {
    assert.ok(CURRENCY_OPTIONS.length >= 21);
    assert.ok(formatCellValue(1250.5, { format: 'currency_ngn' }).includes('1,250.50'));
    assert.ok(formatCellValue(1250.5, { format: 'currency_gbp' }).includes('£'));
    assert.ok(formatCellValue(1250.5, { format: 'currency_eur' }).includes('€'));
    assert.ok(formatCellValue(1250.5, { format: 'currency_jpy' }).includes('¥'));
    assert.ok(formatCellValue(1250.5, { format: 'currency_inr' }).includes('₹'));
    assert.ok(formatCellValue(1250.5, { format: 'currency_ghs' }).includes('₵'));
    assert.ok(formatCellValue(1250.5, { format: 'currency_zar' }).includes('R'));
    assert.ok(formatCellValue(1250.5, { format: 'currency_kes' }).includes('KSh'));
    assert.ok(formatCellValue(1250.5, { format: 'currency_xof' }).includes('CFA'));
    assert.ok(formatCellValue(1250.5, { format: 'currency_chf' }).includes('CHF'));
    assert.equal(formatCellValue(12345, { format: 'scientific', decimals: 2 }), '1.23E+4');
    assert.equal(formatCellValue(12345, { format: 'text' }), '12345');
  });

  await test('PDF binary page creation respects Legal & A3 landscape dimensions', async () => {
    const d = await PDFDocument.create();
    const legal = resolvePaperDimensions('Legal', 'portrait');
    const a3l = resolvePaperDimensions('A3', 'landscape');
    d.addPage([legal.ptW, legal.ptH]);
    d.addPage([a3l.ptW, a3l.ptH]);
    const saved = await PDFDocument.load(await d.save());
    assert.equal(Math.round(saved.getPage(0).getSize().height), 1008);
    assert.equal(Math.round(saved.getPage(1).getSize().width), 1191);
  });

  // ---------------------------------------------------------------------------
  // 9. WPS Ribbon Helpers & Default A4 Standards
  // ---------------------------------------------------------------------------
  await test('Default Word page setup uses A4 paper size and WPS presets are populated', () => {
    assert.equal(DEFAULT_WORD_PAGE_SETUP.paperSize, 'A4');
    assert.ok(WORD_THEMES.length >= 4);
    assert.ok(EQUATION_PRESETS.length >= 10);
    assert.ok(SHAPE_SNIPPETS.length >= 5);
    assert.ok(PAGE_BORDER_STYLES.navy.outline);
  });

  await test('WPS helpers: cover pages, WordArt escaping, 5 citation styles, thesaurus & stats', () => {
    const execCover = buildCoverPageHtml('executive', 'Ominet Digital', 'Annual Audit', 'Jane Doe');
    const policyCover = buildCoverPageHtml('policy', 'Ominet Digital', 'Procurement Policy', 'John Smith');
    const boardCover = buildCoverPageHtml('board', 'Ominet Digital', 'Q4 Review', 'Board Sec');
    assert.ok(execCover.includes('OMINET DIGITAL') && execCover.includes('cortexa-page-break'));
    assert.ok(policyCover.includes('STANDARD OPERATING POLICY'));
    assert.ok(boardCover.includes('BOARD BRIEFING PAPER'));

    const art = buildWordArtHtml('<Script> Alert', 'cyan');
    assert.ok(!art.includes('<Script>'));
    assert.ok(art.includes('&lt;Script&gt;'));

    const entry = { author: 'Ada Lovelace', year: '2026', title: 'Engine Notes', source: 'CORTEXA Press' };
    assert.ok(formatCitation('APA', entry).reference.includes('Ada Lovelace (2026).'));
    assert.ok(formatCitation('MLA', entry).inText.includes('Lovelace'));
    assert.ok(formatCitation('Harvard', entry).reference.includes("'Engine Notes'"));
    assert.ok(formatCitation('Chicago', entry).reference.includes('2026. "Engine Notes."'));
    assert.equal(formatCitation('IEEE', entry).inText, '[1]');

    const syns = lookupSynonyms('approve');
    assert.ok(syns.includes('authorize') && syns.includes('ratify'));
    assert.ok(lookupSynonyms('ratify').includes('approve'));

    const stats = computeDocStats('First sentence here. Second sentence follows!\n\nNew paragraph.');
    assert.equal(stats.words, 8);
    assert.equal(stats.paragraphs, 2);
    assert.ok(stats.sentences >= 2);
    assert.equal(stats.estimatedPages, 1);
    assert.equal(stats.readingTimeMin, 1);
  });

  // ---------------------------------------------------------------------------
  // 10. Advanced OCR Engine Parsers, Builders & Searchable PDF
  // ---------------------------------------------------------------------------
  await test('OCR engine: Otsu threshold, text cleanup & table extraction', () => {
    const hist = new Array<number>(256).fill(0);
    hist[40] = 500;
    hist[210] = 500;
    const t = computeOtsuThreshold(hist, 1000);
    assert.ok(t >= 60 && t <= 200);

    const cleaned = cleanOcrText('procure-\nment   |||\n\n\nreport');
    assert.ok(cleaned.includes('procurement'));
    assert.ok(!cleaned.includes('|||'));

    const tblText = [
      'Item          Qty   Amount',
      'Laser Toner   2     240.00',
      'A4 Paper Box  5     150.00',
    ].join('\n');
    const tables = extractTablesFromOcrLines(tblText);
    assert.equal(tables.length, 1);
    assert.equal(tables[0].length, 3);
    assert.equal(tables[0][1][0], 'Laser Toner');
  });

  await test('OCR engine: financial invoice parser & Finance Sheet workbook builder', () => {
    const invoice = [
      'APEX OFFICE SUPPLIES LTD',
      'TAX INVOICE',
      'Invoice No: INV-2026-441',
      'Date: 2026-11-18',
      'Currency: USD',
      'Laptop Dock      2   150.00   300.00',
      'Ergonomic Chair  1   450.00   450.00',
      'Subtotal: $750.00',
      'VAT: $56.25',
      'Total Due: $806.25',
    ].join('\n');

    const fin = parseFinancialDocumentFromText(invoice);
    assert.equal(fin.isLikelyFinancial, true);
    assert.equal(fin.documentType, 'invoice');
    assert.equal(fin.vendor, 'APEX OFFICE SUPPLIES LTD');
    assert.equal(fin.referenceNumber, 'INV-2026-441');
    assert.equal(fin.currencyCode, 'USD');
    assert.equal(fin.items.length, 2);
    assert.equal(fin.tax, 56.25);
    assert.equal(fin.total, 806.25);

    const wb = ocrFinanceToWorkbook(fin, [], 'Scanned Invoice');
    const ev2 = new WorkbookEvaluator(wb);
    const sh = wb.sheets[0];
    assert.equal(ev2.evaluateCell(sh, 'D8'), 300);
    assert.equal(ev2.evaluateCell(sh, 'D9'), 450);
    assert.equal(ev2.evaluateCell(sh, 'D11'), 750);
    assert.equal(ev2.evaluateCell(sh, 'D13'), 806.25);
  });

  await test('OCR engine: letter parser, Word HTML converter & searchable PDF bytes', async () => {
    const letterTxt = [
      'Ministry of Finance & Planning',
      'Our Ref: EXT/MIN/2026/901',
      'Date: 12 Nov 2026',
      'Subject: Annual Compliance Filing Notice',
      '',
      'Please submit your audited schedules within fourteen working days.',
    ].join('\n');
    const letter = parseLetterFromText(letterTxt);
    assert.equal(letter.sender, 'Ministry of Finance & Planning');
    assert.equal(letter.referenceNumber, 'EXT/MIN/2026/901');
    assert.equal(letter.subject, 'Annual Compliance Filing Notice');

    const html = ocrResultsToWordHtml(
      [
        {
          pageNumber: 1,
          text: letterTxt,
          cleanedText: letterTxt,
          confidence: 94,
          lines: [],
          wordCount: 20,
          durationMs: 500,
          imageWidth: 800,
          imageHeight: 1100,
          language: 'eng',
          tables: [[['Col A', 'Col B'], ['1', '2']]],
          financial: parseFinancialDocumentFromText(letterTxt),
          letter,
        },
      ],
      'Scanned Notice',
    );
    assert.ok(html.includes('<h1>Scanned Notice</h1>'));
    assert.ok(html.includes('<table>'));
    assert.ok(html.includes('94%'));

    const pdfBytes = await buildSearchablePdfBytes('Searchable Test', [
      {
        text: 'CORTEXA Searchable Layer Verified',
        paperSize: 'A4',
        orientation: 'portrait',
      },
    ]);
    const loaded = await PDFDocument.load(pdfBytes);
    assert.equal(loaded.getPageCount(), 1);
    assert.equal(loaded.getTitle(), 'Searchable Test');
  });

  console.log(`\nSummary: ${passed} passed, ${failed} failed`);
  if (failed > 0) process.exit(1);
}

void run();
