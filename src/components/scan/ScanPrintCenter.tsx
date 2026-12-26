import React, { useEffect, useRef, useState } from 'react';
import {
  ArrowLeft,
  ArrowRight,
  Camera,
  CheckCircle2,
  Crop,
  Download,
  FileSpreadsheet,
  FileText,
  FileType2,
  Loader2,
  Mail,
  Printer,
  RotateCw,
  ScanText,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  AdvancedOcrResult,
  buildReplyLetterHtml,
  buildSearchablePdfBytes,
  loadImageToCanvas,
  OCR_LANGUAGES,
  OCR_PRESETS,
  OcrLanguage,
  OcrPreset,
  OcrPsmMode,
  ocrFinanceToWorkbook,
  ocrResultsToWordHtml,
  preprocessImageCanvas,
  runAdvancedOcr,
} from '../../lib/ocrEngine';
import { loadScanBatch, saveScanBatch, StoredScanPage } from '../../lib/offlineStore';
import { uint8ToBase64 } from '../../lib/pdfEngine';
import { triggerDownload } from '../../lib/wordInterop';
import { createCorrespondence, createDocument } from '../../services/documentService';
import { DEFAULT_WORD_PAGE_SETUP } from '../../data/templates';
import { PAPER_SIZE_LIST, PaperSizeId } from '../../data/officeStandards';
import type { OfficeDocument, Organisation, SessionActor } from '../../types/office';

interface ScanPageItem extends StoredScanPage {
  ocrResult?: AdvancedOcrResult;
}

interface Props {
  actor: SessionActor;
  org: Organisation;
  documents: OfficeDocument[];
  onDocCreated: (doc: OfficeDocument, openNow?: boolean) => void;
  onRefreshCorrespondence: () => void;
  onToast: (msg: string) => void;
}

export function ScanPrintCenter({
  actor,
  org,
  documents,
  onDocCreated,
  onRefreshCorrespondence,
  onToast,
}: Props) {
  const [tab, setTab] = useState<'scan' | 'print'>('scan');
  const [pages, setPages] = useState<ScanPageItem[]>([]);
  const [activeId, setActiveId] = useState<string | null>(null);
  const [language, setLanguage] = useState<OcrLanguage>('eng');
  const [psm, setPsm] = useState<OcrPsmMode>('auto');
  const [autoCrop, setAutoCrop] = useState(false);
  const [contrast, setContrast] = useState(15);
  const [brightness, setBrightness] = useState(0);
  const [threshold, setThreshold] = useState(0); // 0 = auto Otsu
  const [batchTitle, setBatchTitle] = useState('Scanned Institutional Packet');
  const [ocrProgress, setOcrProgress] = useState<{ label: string; pct: number } | null>(null);
  const [cameraActive, setCameraActive] = useState(false);

  // Print console state
  const [printPaper, setPrintPaper] = useState<PaperSizeId>('A4');
  const [printOrientation, setPrintOrientation] = useState<'portrait' | 'landscape'>('portrait');
  const [printColor, setPrintColor] = useState<'color' | 'grayscale'>('color');
  const [printHeader, setPrintHeader] = useState(`${org.letterheadLine1 || org.name}`);
  const [printFooter, setPrintFooter] = useState('CORTEXA Office · Official Printed Record');
  const [printDocId, setPrintDocId] = useState<string>('');

  const fileRef = useRef<HTMLInputElement>(null);
  const camInputRef = useRef<HTMLInputElement>(null);
  const previewRef = useRef<HTMLCanvasElement>(null);
  const videoRef = useRef<HTMLVideoElement>(null);
  const streamRef = useRef<MediaStream | null>(null);

  const activePage = pages.find((p) => p.id === activeId) || pages[0] || null;

  // Restore saved offline scan batch on mount
  useEffect(() => {
    void (async () => {
      const stored = await loadScanBatch();
      if (stored.length) {
        setPages(stored);
        setActiveId(stored[0].id);
      }
    })();
    return () => {
      if (streamRef.current) streamRef.current.getTracks().forEach((t) => t.stop());
    };
  }, []);

  // Persist scan batch to IndexedDB for offline resilience
  useEffect(() => {
    const clean: StoredScanPage[] = pages.map(({ ocrResult: _unused, ...rest }) => rest);
    void saveScanBatch(clean);
  }, [pages]);

  // Live canvas enhancement preview
  useEffect(() => {
    if (!activePage || !previewRef.current) return;
    let cancelled = false;
    void (async () => {
      try {
        const raw = await loadImageToCanvas(activePage.originalDataUrl);
        if (cancelled || !previewRef.current) return;
        const processed = preprocessImageCanvas(raw, {
          preset: activePage.preset,
          rotation: activePage.rotation,
          contrast,
          brightness,
          threshold,
          autoCrop,
          upscale: false,
        });
        const dest = previewRef.current;
        dest.width = processed.width;
        dest.height = processed.height;
        dest.getContext('2d')?.drawImage(processed, 0, 0);
      } catch {
        // ignore invalid image
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [activePage, contrast, brightness, threshold, autoCrop]);

  const stopCamera = () => {
    if (streamRef.current) {
      streamRef.current.getTracks().forEach((t) => t.stop());
      streamRef.current = null;
    }
    setCameraActive(false);
  };

  const startCamera = async () => {
    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: { ideal: 'environment' }, width: { ideal: 1920 }, height: { ideal: 1080 } },
        audio: false,
      });
      streamRef.current = stream;
      setCameraActive(true);
      requestAnimationFrame(() => {
        if (videoRef.current) {
          videoRef.current.srcObject = stream;
          void videoRef.current.play();
        }
      });
    } catch {
      onToast('Camera unavailable in this browser — opening photo capture fallback.');
      camInputRef.current?.click();
    }
  };

  const snapFromCamera = () => {
    const v = videoRef.current;
    if (!v) return;
    const c = document.createElement('canvas');
    c.width = v.videoWidth || 1280;
    c.height = v.videoHeight || 720;
    c.getContext('2d')?.drawImage(v, 0, 0, c.width, c.height);
    const id = `scan-${Date.now().toString(36)}`;
    const newPage: ScanPageItem = {
      id,
      name: `Scan ${pages.length + 1}`,
      originalDataUrl: c.toDataURL('image/jpeg', 0.9),
      rotation: 0,
      preset: 'auto',
      createdAt: new Date().toISOString(),
    };
    setPages((prev) => [...prev, newPage]);
    setActiveId(id);
    onToast('Captured page into scan queue.');
  };

  const handleUploadFiles = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    e.target.value = '';
    if (!files.length) return;
    const added: ScanPageItem[] = [];
    for (const f of files) {
      try {
        const canvas = await loadImageToCanvas(f);
        added.push({
          id: `scan-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
          name: f.name.replace(/\.[^.]+$/, ''),
          originalDataUrl: canvas.toDataURL('image/jpeg', 0.88),
          rotation: 0,
          preset: 'auto',
          createdAt: new Date().toISOString(),
        });
      } catch {
        onToast(`Skipped unreadable file: ${f.name}`);
      }
    }
    if (added.length) {
      setPages((prev) => [...prev, ...added]);
      setActiveId(added[0].id);
      onToast(`Added ${added.length} page(s) to scan queue.`);
    }
  };

  const updateActive = (patch: Partial<ScanPageItem>) => {
    if (!activePage) return;
    setPages((prev) => prev.map((p) => (p.id === activePage.id ? { ...p, ...patch } : p)));
  };

  const movePage = (idx: number, dir: -1 | 1) => {
    const target = idx + dir;
    if (target < 0 || target >= pages.length) return;
    setPages((prev) => {
      const next = [...prev];
      const [item] = next.splice(idx, 1);
      next.splice(target, 0, item);
      return next;
    });
  };

  const deletePage = (id: string) => {
    setPages((prev) => prev.filter((p) => p.id !== id));
    if (activeId === id) setActiveId(null);
  };

  const runBatchOcr = async (onlyActive = false): Promise<AdvancedOcrResult[]> => {
    const targets = onlyActive && activePage ? [activePage] : pages;
    if (!targets.length) return [];
    const results: AdvancedOcrResult[] = [];
    const updatedMap = new Map<string, AdvancedOcrResult>();

    for (let i = 0; i < targets.length; i++) {
      const pg = targets[i];
      setOcrProgress({
        label: `Page ${i + 1}/${targets.length}: Preparing…`,
        pct: Math.round((i / targets.length) * 100),
      });
      const raw = await loadImageToCanvas(pg.originalDataUrl);
      const res = await runAdvancedOcr(raw, {
        language,
        psm,
        pageNumber: i + 1,
        preprocess: {
          preset: pg.preset,
          rotation: pg.rotation,
          contrast,
          brightness,
          threshold,
          autoCrop,
          upscale: true,
        },
        onProgress: (pct, stage) => {
          setOcrProgress({
            label: `Page ${i + 1}/${targets.length}: ${stage}`,
            pct: Math.round(((i + pct / 100) / targets.length) * 100),
          });
        },
      });
      results.push(res);
      updatedMap.set(pg.id, res);
    }

    setPages((prev) =>
      prev.map((p) => {
        const res = updatedMap.get(p.id);
        return res ? { ...p, ocrResult: res, ocrText: res.cleanedText, ocrConfidence: res.confidence } : p;
      }),
    );
    setOcrProgress(null);
    onToast(`OCR completed on ${results.length} page(s).`);
    return results;
  };

  const ensureOcrResults = async (): Promise<AdvancedOcrResult[]> => {
    const existing = pages.map((p) => p.ocrResult).filter((r): r is AdvancedOcrResult => Boolean(r));
    if (existing.length === pages.length && existing.length > 0) return existing;
    return runBatchOcr(false);
  };

  const handleBuildSearchablePdf = async () => {
    if (!pages.length) return;
    try {
      const results = await ensureOcrResults();
      const pageInputs = await Promise.all(
        pages.map(async (pg, idx) => {
          const raw = await loadImageToCanvas(pg.originalDataUrl);
          const proc = preprocessImageCanvas(raw, {
            preset: pg.preset,
            rotation: pg.rotation,
            contrast,
            brightness,
            threshold,
            autoCrop,
            upscale: true,
          });
          const dataUrl = proc.toDataURL('image/jpeg', 0.85);
          const res = results[idx];
          return {
            imageDataUrl: dataUrl,
            text: res?.cleanedText || pg.ocrText || '',
            lines: res?.lines,
            sourceWidth: proc.width,
            sourceHeight: proc.height,
            paperSize: printPaper,
            orientation: printOrientation,
          };
        }),
      );
      const pdfBytes = await buildSearchablePdfBytes(batchTitle, pageInputs);
      triggerDownload(new Blob([new Uint8Array(pdfBytes)], { type: 'application/pdf' }), `${batchTitle}-searchable.pdf`);

      const pdfDoc = await createDocument(actor, {
        orgId: org.id,
        orgCode: org.code,
        kind: 'pdf',
        title: `${batchTitle} (Searchable OCR)`,
        department: actor.department,
        moduleLink: 'Documents',
        summary: `Scanned ${pages.length} page(s) with embedded searchable OCR text layer.`,
        bodyContent: JSON.stringify({
          sourceName: `${batchTitle}.pdf`,
          pageCount: pages.length,
          annotations: [],
          extractedTextPreview: results.map((r) => r.cleanedText).join('\n').slice(0, 1800),
          pageSetup: { paperSize: printPaper, orientation: printOrientation, showRuler: true, rulerUnit: 'cm' },
          inlinePdfBase64: pdfBytes.byteLength < 280_000 ? uint8ToBase64(pdfBytes) : undefined,
        }),
      });
      onDocCreated(pdfDoc, true);
      onToast(`Searchable PDF built & opened (${pdfDoc.referenceNumber}).`);
    } catch (err) {
      setOcrProgress(null);
      onToast(`Searchable PDF failed: ${err instanceof Error ? err.message : 'Error'}`);
    }
  };

  const handleSendToWord = async () => {
    if (!pages.length) return;
    try {
      const results = await ensureOcrResults();
      const html = ocrResultsToWordHtml(results, batchTitle);
      const wordDoc = await createDocument(actor, {
        orgId: org.id,
        orgCode: org.code,
        kind: 'word',
        title: `${batchTitle} (Word OCR)`,
        department: actor.department,
        moduleLink: 'Documents',
        summary: `Converted from ${pages.length} scanned page(s) via Picture-to-Word OCR.`,
        bodyContent: JSON.stringify({ html, pageSetup: DEFAULT_WORD_PAGE_SETUP, trackedChanges: [] }),
      });
      onDocCreated(wordDoc, true);
      onToast(`Sent scan to CORTEXA Word (${wordDoc.referenceNumber}).`);
    } catch (err) {
      setOcrProgress(null);
      onToast(`Conversion failed: ${err instanceof Error ? err.message : 'Error'}`);
    }
  };

  const handleSendToFinanceSheet = async () => {
    if (!pages.length) return;
    try {
      const results = await ensureOcrResults();
      const primary = results[0];
      const wb = ocrFinanceToWorkbook(
        primary.financial,
        results.flatMap((r) => r.tables),
        batchTitle,
      );
      const sheetDoc = await createDocument(actor, {
        orgId: org.id,
        orgCode: org.code,
        kind: 'sheet',
        title: `${primary.financial.vendor || batchTitle} (${primary.financial.documentType})`,
        department: 'Finance & Accounts',
        moduleLink: 'Finance',
        summary: `Scanned financial extract · ${primary.financial.currencyCode} ${primary.financial.total.toFixed(2)}`,
        bodyContent: JSON.stringify(wb),
      });
      onDocCreated(sheetDoc, true);
      onToast(`Sent parsed ${primary.financial.documentType} to Finance / CORTEXA Sheet.`);
    } catch (err) {
      setOcrProgress(null);
      onToast(`Finance extraction failed: ${err instanceof Error ? err.message : 'Error'}`);
    }
  };

  const handleLogSecretaryLetter = async () => {
    if (!pages.length) return;
    try {
      const results = await ensureOcrResults();
      const parsed = results[0].letter;
      const wordDoc = await createDocument(actor, {
        orgId: org.id,
        orgCode: org.code,
        kind: 'word',
        title: `Reply: ${parsed.subject}`,
        department: 'Administration & Secretariat',
        moduleLink: 'Correspondence',
        summary: `Draft reply linked to scanned incoming letter from ${parsed.sender}.`,
        bodyContent: JSON.stringify({
          html: buildReplyLetterHtml(parsed, org, actor.displayName),
          pageSetup: DEFAULT_WORD_PAGE_SETUP,
          trackedChanges: [],
        }),
      });
      await createCorrespondence(actor, {
        orgId: org.id,
        direction: 'incoming',
        referenceNumber: parsed.referenceNumber || `${org.code}/IN/${new Date().getFullYear()}/${Math.floor(100 + Math.random() * 899)}`,
        subject: parsed.subject,
        counterparty: parsed.sender,
        department: 'Administration & Secretariat',
        status: 'Draft Reply',
        linkedDocId: wordDoc.id,
      });
      onRefreshCorrespondence();
      onDocCreated(wordDoc, true);
      onToast(`Logged incoming letter in Correspondence & opened Word reply draft.`);
    } catch (err) {
      setOcrProgress(null);
      onToast(`Secretary logging failed: ${err instanceof Error ? err.message : 'Error'}`);
    }
  };

  const selectedPrintDoc = documents.find((d) => d.id === printDocId) || null;

  return (
    <div className="h-full flex flex-col bg-[#F4F1E8] dark:bg-[#0B081F]">
      {/* Header */}
      <div className="no-print px-6 py-3.5 bg-white dark:bg-[#120C34] border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-lg font-bold text-[#170F42] dark:text-[#F4F1E8]">Scan, OCR &amp; Print Center</h1>
          <p className="text-xs text-slate-500 dark:text-slate-400">
            Capture paper records, run offline/online OCR, route directly to Word, Sheet, PDF, Finance &amp; Secretary, and print cleanly.
          </p>
        </div>
        <div className="inline-flex rounded-md border border-slate-300 dark:border-slate-700 overflow-hidden text-xs">
          <button
            type="button"
            onClick={() => setTab('scan')}
            className={`px-3.5 py-1.5 font-medium inline-flex items-center gap-1.5 ${
              tab === 'scan' ? 'bg-[#170F42] text-[#F4F1E8]' : 'bg-white dark:bg-[#120C34] text-slate-600 dark:text-slate-300'
            }`}
          >
            <ScanText className="w-3.5 h-3.5" /> Scanner &amp; OCR ({pages.length})
          </button>
          <button
            type="button"
            onClick={() => setTab('print')}
            className={`px-3.5 py-1.5 font-medium inline-flex items-center gap-1.5 ${
              tab === 'print' ? 'bg-[#170F42] text-[#F4F1E8]' : 'bg-white dark:bg-[#120C34] text-slate-600 dark:text-slate-300'
            }`}
          >
            <Printer className="w-3.5 h-3.5" /> Printer Console
          </button>
        </div>
      </div>

      {tab === 'scan' ? (
        <div className="flex-1 overflow-y-auto p-5 md:p-6 grid grid-cols-1 lg:grid-cols-12 gap-5">
          {/* Left: Capture & Batch Queue */}
          <div className="lg:col-span-8 flex flex-col gap-4">
            <div className="no-print flex flex-wrap items-center gap-2">
              <input ref={fileRef} type="file" accept="image/*" multiple className="hidden" onChange={handleUploadFiles} />
              <input ref={camInputRef} type="file" accept="image/*" capture="environment" className="hidden" onChange={handleUploadFiles} />
              <button
                type="button"
                onClick={() => fileRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-md bg-[#170F42] text-[#F4F1E8] text-xs font-semibold"
              >
                <Upload className="w-3.5 h-3.5" /> Upload Scans / Photos
              </button>
              <button
                type="button"
                onClick={() => (cameraActive ? stopCamera() : void startCamera())}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-md bg-[#0B8CD0] text-white text-xs font-semibold"
              >
                <Camera className="w-3.5 h-3.5" /> {cameraActive ? 'Close Camera' : 'Open Scanner Camera'}
              </button>
              <input
                value={batchTitle}
                onChange={(e) => setBatchTitle(e.target.value)}
                placeholder="Batch / packet title"
                className="flex-1 min-w-[180px] px-3 py-2 text-xs rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#120C34]"
              />
            </div>

            {/* Live Preview or Camera */}
            <div className="rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#120C34] min-h-[340px] flex items-center justify-center p-4 relative overflow-hidden">
              {cameraActive ? (
                <div className="flex flex-col items-center gap-3 w-full">
                  <video ref={videoRef} playsInline muted className="max-h-[420px] w-full object-contain rounded bg-black" />
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={snapFromCamera}
                      className="px-5 py-2 rounded-md bg-[#0B8CD0] text-white text-xs font-semibold"
                    >
                      Snap Page to Queue
                    </button>
                    <button
                      type="button"
                      onClick={stopCamera}
                      className="px-4 py-2 rounded-md border border-slate-300 dark:border-slate-700 text-xs"
                    >
                      Done Scanning
                    </button>
                  </div>
                </div>
              ) : activePage ? (
                <canvas ref={previewRef} className="max-h-[460px] max-w-full object-contain shadow-sm border border-slate-200 dark:border-slate-700" />
              ) : (
                <div className="text-center max-w-md space-y-2 text-xs text-slate-500 p-8">
                  <ScanText className="w-10 h-10 mx-auto text-[#0B8CD0]" />
                  <div className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">No pages in scan queue</div>
                  <p>
                    Upload photos from a flatbed scanner or phone, or open your device camera to build a multi-page packet. Scans are cached offline in IndexedDB until you export or delete them.
                  </p>
                </div>
              )}
            </div>

            {/* Page Thumbnail Strip */}
            {pages.length > 0 && (
              <div className="flex items-center gap-2.5 overflow-x-auto pb-2">
                {pages.map((pg, idx) => (
                  <div
                    key={pg.id}
                    onClick={() => setActiveId(pg.id)}
                    className={`shrink-0 w-28 rounded-lg border p-1.5 cursor-pointer bg-white dark:bg-[#120C34] space-y-1.5 ${
                      activePage?.id === pg.id ? 'border-[#0B8CD0] ring-2 ring-[#0B8CD0]/30' : 'border-slate-200 dark:border-slate-700'
                    }`}
                  >
                    <img src={pg.originalDataUrl} alt={pg.name} className="w-full h-24 object-cover rounded border border-slate-100 dark:border-slate-800" />
                    <div className="text-[10px] font-medium truncate text-[#170F42] dark:text-[#F4F1E8]">
                      #{idx + 1} · {pg.name}
                    </div>
                    <div className="flex items-center justify-between text-[10px]">
                      <div className="flex items-center gap-0.5">
                        <button type="button" onClick={(e) => { e.stopPropagation(); movePage(idx, -1); }} disabled={idx === 0} className="p-0.5 disabled:opacity-30"><ArrowLeft className="w-3 h-3" /></button>
                        <button type="button" onClick={(e) => { e.stopPropagation(); movePage(idx, 1); }} disabled={idx === pages.length - 1} className="p-0.5 disabled:opacity-30"><ArrowRight className="w-3 h-3" /></button>
                      </div>
                      {pg.ocrConfidence !== undefined && (
                        <span className="text-emerald-600 dark:text-emerald-400 font-mono">{pg.ocrConfidence}%</span>
                      )}
                      <button type="button" onClick={(e) => { e.stopPropagation(); deletePage(pg.id); }} className="p-0.5 text-rose-600 hover:bg-rose-50 rounded"><Trash2 className="w-3 h-3" /></button>
                    </div>
                  </div>
                ))}
              </div>
            )}

            {/* Active Page OCR Text */}
            {activePage?.ocrText && (
              <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg p-4 space-y-2 text-xs">
                <div className="flex items-center justify-between">
                  <span className="font-semibold text-[#170F42] dark:text-[#F4F1E8] inline-flex items-center gap-1.5">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" /> Extracted OCR Text ({activePage.ocrConfidence}% confidence)
                  </span>
                </div>
                <textarea
                  rows={6}
                  value={activePage.ocrText}
                  onChange={(e) => updateActive({ ocrText: e.target.value })}
                  className="w-full p-2.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] font-mono text-[11px]"
                />
              </div>
            )}
          </div>

          {/* Right: Enhancement, OCR Settings & Routing */}
          <div className="lg:col-span-4 space-y-4 text-xs">
            <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg p-4 space-y-3">
              <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">Scan Image Enhancement</div>
              <label className="block space-y-1">
                <span className="text-[11px] text-slate-500">Filter Preset</span>
                <select
                  value={activePage?.preset || 'auto'}
                  disabled={!activePage}
                  onChange={(e) => updateActive({ preset: e.target.value as OcrPreset })}
                  className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]"
                >
                  {OCR_PRESETS.map((p) => (
                    <option key={p.id} value={p.id}>{p.label}</option>
                  ))}
                </select>
              </label>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  disabled={!activePage}
                  onClick={() => updateActive({ rotation: ((activePage?.rotation || 0) + 90) % 360 })}
                  className="flex-1 inline-flex items-center justify-center gap-1.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 disabled:opacity-40"
                >
                  <RotateCw className="w-3.5 h-3.5" /> Rotate ({activePage?.rotation || 0}°)
                </button>
                <button
                  type="button"
                  onClick={() => setAutoCrop((v) => !v)}
                  className={`flex-1 inline-flex items-center justify-center gap-1.5 py-1.5 rounded border ${
                    autoCrop ? 'border-[#0B8CD0] bg-[#0B8CD0]/15 text-[#0B8CD0] font-semibold' : 'border-slate-300 dark:border-slate-700'
                  }`}
                >
                  <Crop className="w-3.5 h-3.5" /> Auto-Crop
                </button>
              </div>
              <label className="block space-y-1">
                <span className="text-[11px] text-slate-500">Contrast ({contrast})</span>
                <input type="range" min={-20} max={80} value={contrast} onChange={(e) => setContrast(Number(e.target.value))} className="w-full" />
              </label>
              <label className="block space-y-1">
                <span className="text-[11px] text-slate-500">Brightness ({brightness})</span>
                <input type="range" min={-40} max={40} value={brightness} onChange={(e) => setBrightness(Number(e.target.value))} className="w-full" />
              </label>
              <label className="block space-y-1">
                <span className="text-[11px] text-slate-500">B&amp;W Threshold ({threshold === 0 ? 'Auto Otsu' : threshold})</span>
                <input type="range" min={0} max={220} value={threshold} onChange={(e) => setThreshold(Number(e.target.value))} className="w-full" />
              </label>
            </div>

            <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg p-4 space-y-3">
              <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">OCR Engine Settings</div>
              <div className="grid grid-cols-2 gap-2">
                <label className="space-y-1">
                  <span className="text-[11px] text-slate-500">Language</span>
                  <select value={language} onChange={(e) => setLanguage(e.target.value as OcrLanguage)} className="w-full px-2 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]">
                    {OCR_LANGUAGES.map((l) => <option key={l.id} value={l.id}>{l.label}</option>)}
                  </select>
                </label>
                <label className="space-y-1">
                  <span className="text-[11px] text-slate-500">Mode</span>
                  <select value={psm} onChange={(e) => setPsm(e.target.value as OcrPsmMode)} className="w-full px-2 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]">
                    <option value="auto">Auto Page</option>
                    <option value="receipt">Receipt / Table</option>
                    <option value="single_block">Single Block</option>
                    <option value="single_column">Column</option>
                    <option value="sparse_text">Sparse Text</option>
                  </select>
                </label>
              </div>
              <button
                type="button"
                disabled={!pages.length || ocrProgress !== null}
                onClick={() => void runBatchOcr(false)}
                className="w-full py-2 rounded-md bg-[#0B8CD0] text-white font-semibold inline-flex items-center justify-center gap-1.5 disabled:opacity-50"
              >
                {ocrProgress ? <><Loader2 className="w-3.5 h-3.5 animate-spin" /> {ocrProgress.label} ({ocrProgress.pct}%)</> : <><ScanText className="w-3.5 h-3.5" /> Run Batch OCR ({pages.length} Page{pages.length === 1 ? '' : 's'})</>}
              </button>
            </div>

            <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg p-4 space-y-2">
              <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">Route Scan to CORTEXA Module</div>
              <button
                type="button"
                disabled={!pages.length || ocrProgress !== null}
                onClick={() => void handleBuildSearchablePdf()}
                className="w-full py-2 px-3 rounded-md bg-[#170F42] text-[#F4F1E8] font-semibold inline-flex items-center justify-between disabled:opacity-40"
              >
                <span className="inline-flex items-center gap-2"><FileType2 className="w-3.5 h-3.5 text-[#05E1F7]" /> Searchable PDF + Open</span>
                <Download className="w-3.5 h-3.5 opacity-70" />
              </button>
              <button
                type="button"
                disabled={!pages.length || ocrProgress !== null}
                onClick={() => void handleSendToWord()}
                className="w-full py-2 px-3 rounded-md border border-slate-300 dark:border-slate-700 font-medium inline-flex items-center gap-2 hover:border-[#0B8CD0] disabled:opacity-40"
              >
                <FileText className="w-3.5 h-3.5 text-[#0B8CD0]" /> Picture → CORTEXA Word
              </button>
              <button
                type="button"
                disabled={!pages.length || ocrProgress !== null}
                onClick={() => void handleSendToFinanceSheet()}
                className="w-full py-2 px-3 rounded-md border border-slate-300 dark:border-slate-700 font-medium inline-flex items-center gap-2 hover:border-emerald-600 disabled:opacity-40"
              >
                <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" /> Receipt / Invoice → Finance Sheet
              </button>
              <button
                type="button"
                disabled={!pages.length || ocrProgress !== null}
                onClick={() => void handleLogSecretaryLetter()}
                className="w-full py-2 px-3 rounded-md border border-slate-300 dark:border-slate-700 font-medium inline-flex items-center gap-2 hover:border-[#0B8CD0] disabled:opacity-40"
              >
                <Mail className="w-3.5 h-3.5 text-amber-600" /> Log Letter → Secretary / Reply
              </button>
              <button
                type="button"
                disabled={!pages.length}
                onClick={() => setTab('print')}
                className="w-full py-2 px-3 rounded-md border border-slate-300 dark:border-slate-700 font-medium inline-flex items-center gap-2 hover:border-[#0B8CD0] disabled:opacity-40"
              >
                <Printer className="w-3.5 h-3.5 text-slate-500" /> Print Scan Packet
              </button>
            </div>
          </div>
        </div>
      ) : (
        /* Printer Console Tab */
        <div className="flex-1 overflow-y-auto p-5 md:p-6 grid grid-cols-1 lg:grid-cols-12 gap-5">
          <div className="no-print lg:col-span-4 space-y-4 text-xs">
            <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg p-4 space-y-3">
              <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">Printer &amp; Page Settings</div>
              <label className="block space-y-1">
                <span className="text-[11px] text-slate-500">Print Source</span>
                <select
                  value={printDocId}
                  onChange={(e) => setPrintDocId(e.target.value)}
                  className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]"
                >
                  <option value="">Current Scan Batch ({pages.length} page{pages.length === 1 ? '' : 's'})</option>
                  {documents.map((d) => (
                    <option key={d.id} value={d.id}>{d.referenceNumber} — {d.title}</option>
                  ))}
                </select>
              </label>
              <div className="grid grid-cols-2 gap-2">
                <label className="space-y-1">
                  <span className="text-[11px] text-slate-500">Paper Size</span>
                  <select value={printPaper} onChange={(e) => setPrintPaper(e.target.value as PaperSizeId)} className="w-full px-2 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]">
                    {PAPER_SIZE_LIST.map((p) => <option key={p.id} value={p.id}>{p.label}</option>)}
                  </select>
                </label>
                <label className="space-y-1">
                  <span className="text-[11px] text-slate-500">Orientation</span>
                  <select value={printOrientation} onChange={(e) => setPrintOrientation(e.target.value as 'portrait' | 'landscape')} className="w-full px-2 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]">
                    <option value="portrait">Portrait</option>
                    <option value="landscape">Landscape</option>
                  </select>
                </label>
              </div>
              <label className="block space-y-1">
                <span className="text-[11px] text-slate-500">Color Output</span>
                <select value={printColor} onChange={(e) => setPrintColor(e.target.value as 'color' | 'grayscale')} className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]">
                  <option value="color">Full Color</option>
                  <option value="grayscale">Black &amp; White / Draft Saver</option>
                </select>
              </label>
              <label className="block space-y-1">
                <span className="text-[11px] text-slate-500">Running Header</span>
                <input value={printHeader} onChange={(e) => setPrintHeader(e.target.value)} className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]" />
              </label>
              <label className="block space-y-1">
                <span className="text-[11px] text-slate-500">Running Footer</span>
                <input value={printFooter} onChange={(e) => setPrintFooter(e.target.value)} className="w-full px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]" />
              </label>
              <button
                type="button"
                onClick={() => window.print()}
                className="w-full py-2.5 rounded-md bg-[#0B8CD0] text-white font-semibold inline-flex items-center justify-center gap-2"
              >
                <Printer className="w-4 h-4" /> Send to Printer / Save PDF
              </button>
              <p className="text-[11px] text-slate-500 leading-relaxed">
                Uses your OS print dialog to connect to any USB, Wi-Fi, network, or virtual PDF printer — works fully offline.
              </p>
            </div>
          </div>

          <div className="lg:col-span-8 space-y-4">
            {selectedPrintDoc ? (
              <div
                className={`print-sheet mx-auto bg-white text-[#170F42] border border-slate-300 shadow-sm p-8 space-y-4 ${
                  printOrientation === 'landscape' ? 'max-w-[920px]' : 'max-w-[680px]'
                } ${printColor === 'grayscale' ? 'grayscale' : ''}`}
              >
                <div className="text-[10px] uppercase tracking-wider text-slate-500 border-b border-slate-200 pb-2 flex justify-between">
                  <span>{printHeader}</span>
                  <span>{selectedPrintDoc.referenceNumber}</span>
                </div>
                <h2 className="text-xl font-bold">{selectedPrintDoc.title}</h2>
                <p className="text-xs text-slate-600">
                  {selectedPrintDoc.department} · {selectedPrintDoc.moduleLink} · Status: {selectedPrintDoc.status} · v{selectedPrintDoc.versionNumber}
                </p>
                <p className="text-xs leading-relaxed text-slate-700">
                  {selectedPrintDoc.summary || 'Open this record inside Word, Sheet, or PDF for full paginated content printing.'}
                </p>
                <div className="text-[10px] text-slate-400 border-t border-slate-200 pt-2 flex justify-between">
                  <span>{printFooter}</span>
                  <span>{printPaper} · {printOrientation}</span>
                </div>
              </div>
            ) : pages.length > 0 ? (
              <div className="space-y-4">
                {pages.map((pg, idx) => (
                  <div
                    key={pg.id}
                    className={`print-sheet mx-auto bg-white text-[#170F42] border border-slate-300 shadow-sm p-6 space-y-3 ${
                      printOrientation === 'landscape' ? 'max-w-[920px]' : 'max-w-[680px]'
                    } ${printColor === 'grayscale' ? 'grayscale' : ''}`}
                    style={{ breakAfter: idx < pages.length - 1 ? 'page' : 'auto' }}
                  >
                    <div className="text-[10px] text-slate-500 flex justify-between border-b border-slate-200 pb-1.5">
                      <span>{printHeader}</span>
                      <span>Page {idx + 1} of {pages.length}</span>
                    </div>
                    <img src={pg.originalDataUrl} alt={pg.name} className="w-full max-h-[680px] object-contain mx-auto" />
                    <div className="text-[10px] text-slate-400 flex justify-between border-t border-slate-200 pt-1.5">
                      <span>{printFooter}</span>
                      <span>{printPaper} · {printOrientation}</span>
                    </div>
                  </div>
                ))}
              </div>
            ) : (
              <div className="rounded-lg border border-dashed border-slate-300 dark:border-slate-700 p-10 text-center text-xs text-slate-500">
                Select an institutional document from the left or scan pages first to preview and print.
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
