import React, { useMemo, useRef, useState } from 'react';
import {
  Archive,
  ArrowUpRight,
  BarChart3,
  Briefcase,
  CalendarDays,
  ClipboardList,
  FileOutput,
  FileSpreadsheet,
  FileText,
  FileType2,
  FileUp,
  Globe2,
  Lock,
  Plus,
  ScanText,
  Search,
  ShieldCheck,
  Trash2,
  Wallet,
} from 'lucide-react';
import {
  CorrespondenceItem,
  DEPARTMENTS,
  DocumentKind,
  LifecycleStatus,
  ModuleLink,
  NavSection,
  OfficeDocument,
  OfficeTemplate,
  Organisation,
  SessionActor,
} from '../../types/office';
import { ENGINE_LICENSES, OFFICE_TEMPLATES } from '../../data/templates';
import {
  createCorrespondence,
  createDocument,
  deleteDocument,
  linkCorrespondenceDoc,
  transitionDocumentStatus,
} from '../../services/documentService';
import { DocumentEngine } from '../../services/documentEngine';
import { canApproveRole, canDeleteDocument } from '../../services/authBridge';
import { DEFAULT_WORD_PAGE_SETUP } from '../../data/templates';
import { buildReplyLetterHtml, ocrFinanceToWorkbook } from '../../lib/ocrEngine';
import { OcrCaptureModal } from '../shared/OcrCaptureModal';

export interface CreateContextOptions {
  kind: DocumentKind;
  title: string;
  moduleLink: ModuleLink;
  department?: string;
  templateId?: string;
  linkedDocId?: string;
  summary?: string;
}

function kindLabel(k: DocumentKind) {
  return k === 'word' ? 'Word' : k === 'sheet' ? 'Sheet' : 'PDF';
}

function KindIcon({ kind, className = 'w-4 h-4' }: { kind: DocumentKind; className?: string }) {
  if (kind === 'word') return <FileText className={`${className} text-[#0B8CD0]`} />;
  if (kind === 'sheet') return <FileSpreadsheet className={`${className} text-emerald-600`} />;
  return <FileType2 className={`${className} text-rose-600`} />;
}

const IMPORT_ACCEPT = '.docx,.odt,.rtf,.xlsx,.xls,.ods,.csv,.tsv,.pdf,.html,.htm,.md,.txt';

function ImportFileButton({
  onImportFile,
  label = 'Import File',
  className,
}: {
  onImportFile: (file: File, moduleLink?: ModuleLink) => Promise<void>;
  label?: string;
  className?: string;
}) {
  const ref = useRef<HTMLInputElement>(null);
  return (
    <>
      <input
        ref={ref}
        type="file"
        accept={IMPORT_ACCEPT}
        className="hidden"
        onChange={async (e) => {
          const f = e.target.files?.[0];
          e.target.value = '';
          if (f) await onImportFile(f);
        }}
      />
      <button
        onClick={() => ref.current?.click()}
        className={
          className ||
          'flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#120C34] text-[#170F42] dark:text-[#F4F1E8] hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap shrink-0'
        }
      >
        <FileUp className="w-3.5 h-3.5" /> {label}
      </button>
    </>
  );
}

export function WorkspaceOverview({
  org,
  documents,
  correspondence,
  pendingDrafts,
  onOpenDoc,
  onCreateBlank,
  onImportFile,
  onNavigate,
}: {
  org: Organisation;
  documents: OfficeDocument[];
  correspondence: CorrespondenceItem[];
  pendingDrafts: number;
  onOpenDoc: (doc: OfficeDocument) => void;
  onCreateBlank: (kind: DocumentKind) => void;
  onImportFile: (file: File, moduleLink?: ModuleLink) => Promise<void>;
  onNavigate: (sec: NavSection) => void;
}) {
  const counts = useMemo(() => {
    const word = documents.filter((d) => d.kind === 'word').length;
    const sheet = documents.filter((d) => d.kind === 'sheet').length;
    const pdf = documents.filter((d) => d.kind === 'pdf').length;
    const pendingApproval = documents.filter((d) => d.status === 'Internal Review' || d.status === 'Approval').length;
    const archived = documents.filter((d) => d.isArchived).length;
    return { word, sheet, pdf, pendingApproval, archived };
  }, [documents]);

  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-8">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <p className="text-xs font-medium text-slate-500 dark:text-slate-400">
            {org.name} · Central Document Engine
          </p>
          <h1 className="mt-1 text-2xl md:text-3xl font-bold tracking-tight text-[#170F42] dark:text-[#F4F1E8]">
            Unified Office Workspace
          </h1>
          <p className="mt-1.5 text-sm text-slate-600 dark:text-slate-300 max-w-2xl">
            One authoritative Document Engine powering Executive Desk, Secretary Desk, Correspondence, Meetings, Finance, Reports, Approvals, and Archive through Word, Sheet, and PDF.
          </p>
        </div>

        <div className="flex items-center gap-2 flex-wrap">
          <ImportFileButton onImportFile={(f) => onImportFile(f, 'Documents')} />
          <button
            onClick={() => onCreateBlank('word')}
            className="flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-md bg-[#170F42] text-[#F4F1E8] hover:opacity-90 whitespace-nowrap shrink-0"
          >
            <Plus className="w-3.5 h-3.5" /> New Word Doc
          </button>
          <button
            onClick={() => onCreateBlank('sheet')}
            className="flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-md bg-[#0B8CD0] text-white hover:bg-[#0977b3] whitespace-nowrap shrink-0"
          >
            <Plus className="w-3.5 h-3.5" /> New Workbook
          </button>
          <button
            onClick={() => onNavigate('scan')}
            className="flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-md border border-[#0B8CD0]/50 text-[#0B8CD0] bg-white dark:bg-[#120C34] hover:bg-[#0B8CD0]/10 whitespace-nowrap shrink-0"
          >
            <ScanText className="w-3.5 h-3.5" /> Scan &amp; Print
          </button>
          <button
            onClick={() => onCreateBlank('pdf')}
            className="flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#120C34] text-[#170F42] dark:text-[#F4F1E8] whitespace-nowrap shrink-0"
          >
            <Plus className="w-3.5 h-3.5" /> New PDF Workspace
          </button>
        </div>
      </div>

      {pendingDrafts > 0 && (
        <div className="px-4 py-3 rounded-lg border border-amber-300 dark:border-amber-800 bg-amber-50 dark:bg-amber-950/30 text-xs text-amber-900 dark:text-amber-200">
          Offline Recovery: {pendingDrafts} local draft backup(s) detected in browser storage. Open the relevant document and click Save to commit changes.
        </div>
      )}

      {/* KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 border border-slate-200 dark:border-slate-800 rounded-lg bg-white dark:bg-[#120C34] divide-y lg:divide-y-0 lg:divide-x divide-slate-200 dark:divide-slate-800">
        <KpiCell label="Active Documents" value={documents.length} sub={`${counts.word} Word · ${counts.sheet} Sheet · ${counts.pdf} PDF`} />
        <KpiCell label="Awaiting Review / Approval" value={counts.pendingApproval} sub="Open Executive & Approvals queue" onClick={() => onNavigate('approvals')} />
        <KpiCell label="Correspondence Register" value={correspondence.length} sub="Linked incoming & outgoing" onClick={() => onNavigate('correspondence')} />
        <KpiCell label="Archived Records" value={counts.archived} sub={`${org.retentionYears}-year default retention`} onClick={() => onNavigate('archive')} />
      </div>

      {/* Institutional Desks Shortcuts */}
      <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-3 text-xs">
        {[
          { key: 'executive' as NavSection, label: 'Executive Desk', sub: 'Briefs & approvals', icon: Briefcase },
          { key: 'secretary' as NavSection, label: 'Secretary Desk', sub: 'Letters & memos', icon: ClipboardList },
          { key: 'meetings' as NavSection, label: 'Meetings', sub: 'Agendas & minutes', icon: CalendarDays },
          { key: 'finance' as NavSection, label: 'Finance', sub: 'Budgets & procurement', icon: Wallet },
          { key: 'reports' as NavSection, label: 'Reports', sub: 'Narrative & analytics', icon: BarChart3 },
          { key: 'connect' as NavSection, label: 'CORTEXA Connect', sub: 'Sharing boundary', icon: Globe2 },
        ].map(({ key, label, sub, icon: Icon }) => (
          <button
            key={key}
            onClick={() => onNavigate(key)}
            className="p-3.5 text-left rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#120C34] hover:border-[#0B8CD0] transition-colors space-y-1"
          >
            <Icon className="w-4 h-4 text-[#0B8CD0]" />
            <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{label}</div>
            <div className="text-[11px] text-slate-500">{sub}</div>
          </button>
        ))}
      </div>

      {/* Recent Shared Records Table */}
      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <h2 className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">Recent Institutional Records</h2>
          <button onClick={() => onNavigate('templates')} className="text-xs font-medium text-[#0B8CD0] hover:underline flex items-center gap-1">
            Browse Templates <ArrowUpRight className="w-3.5 h-3.5" />
          </button>
        </div>
        <div className="overflow-x-auto">
          {documents.length === 0 ? (
            <div className="p-8 text-center text-sm text-slate-500">
              No records yet. Create a new Word document, Workbook, import a file, or choose an institutional template.
            </div>
          ) : (
            <table className="w-full text-xs">
              <thead className="bg-[#FAF9F5] dark:bg-[#170F42] text-slate-500 dark:text-slate-400 border-b border-slate-200 dark:border-slate-800">
                <tr>
                  <th className="text-left px-5 py-2.5 font-semibold">Document</th>
                  <th className="text-left px-3 py-2.5 font-semibold">Reference</th>
                  <th className="text-left px-3 py-2.5 font-semibold">Module</th>
                  <th className="text-left px-3 py-2.5 font-semibold">Status</th>
                  <th className="text-right px-5 py-2.5 font-semibold">Updated</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {documents.slice(0, 12).map((d) => (
                  <tr
                    key={d.id}
                    onClick={() => onOpenDoc(d)}
                    className="hover:bg-slate-50 dark:hover:bg-slate-900/40 cursor-pointer"
                  >
                    <td className="px-5 py-3">
                      <div className="flex items-center gap-2.5">
                        <KindIcon kind={d.kind} />
                        <div>
                          <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{d.title}</div>
                          <div className="text-[11px] text-slate-500">{kindLabel(d.kind)} · {d.department}</div>
                        </div>
                      </div>
                    </td>
                    <td className="px-3 py-3 font-mono text-[11px] text-slate-600 dark:text-slate-300 tabular-nums">{d.referenceNumber}</td>
                    <td className="px-3 py-3 text-slate-600 dark:text-slate-300">{d.moduleLink}</td>
                    <td className="px-3 py-3">
                      <span className="text-slate-700 dark:text-slate-200 font-medium">
                        {d.status}{d.isArchived ? ' (Locked)' : ''}
                      </span>
                    </td>
                    <td className="px-5 py-3 text-right text-slate-500 tabular-nums">
                      v{d.versionNumber} · {new Date(d.updatedAt).toLocaleDateString()}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      </div>
    </div>
  );
}

function KpiCell({ label, value, sub, onClick }: { label: string; value: number; sub: string; onClick?: () => void }) {
  return (
    <div onClick={onClick} className={`p-5 ${onClick ? 'cursor-pointer hover:bg-slate-50 dark:hover:bg-slate-900/30' : ''}`}>
      <div className="text-xs text-slate-500 dark:text-slate-400">{label}</div>
      <div className="mt-1.5 text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8] tabular-nums">{value}</div>
      <div className="mt-1 text-[11px] text-slate-500 dark:text-slate-400">{sub}</div>
    </div>
  );
}

export function ExecutiveDeskView({
  actor,
  documents,
  onOpenDoc,
  onDocUpdated,
  onCreateFromContext,
  onToast,
}: {
  actor: SessionActor;
  documents: OfficeDocument[];
  onOpenDoc: (doc: OfficeDocument) => void;
  onDocUpdated: (next: OfficeDocument) => void;
  onCreateFromContext: (opts: CreateContextOptions) => Promise<OfficeDocument | null>;
  onToast: (msg: string) => void;
}) {
  const pending = documents.filter(
    (d) => !d.isArchived && (d.status === 'Internal Review' || d.status === 'Approval' || d.status === 'Draft'),
  );
  const act = async (doc: OfficeDocument, to: LifecycleStatus, decision: 'approved' | 'revision_requested') => {
    const next = await transitionDocumentStatus(actor, doc, to, decision, 'Actioned from Executive Desk');
    onDocUpdated(next);
    onToast(`${doc.referenceNumber} moved to ${to}.`);
  };

  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Executive Desk</h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
            Review, return, or approve institutional submissions directly from the Central Document Engine.
          </p>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <button
            onClick={() =>
              void onCreateFromContext({
                kind: 'word',
                title: 'Executive Briefing Note',
                moduleLink: 'Executive Desk',
                department: 'Executive Office',
                templateId: 'tpl-memo',
                summary: 'Executive directive drafted in CORTEXA Word.',
              })
            }
            className="flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-md bg-[#170F42] text-[#F4F1E8] hover:opacity-90 whitespace-nowrap"
          >
            <Plus className="w-3.5 h-3.5" /> New Executive Brief (Word)
          </button>
          <button
            onClick={() =>
              void onCreateFromContext({
                kind: 'sheet',
                title: 'Executive KPI Summary',
                moduleLink: 'Executive Desk',
                department: 'Executive Office',
                summary: 'Executive dashboard workbook created in CORTEXA Sheet.',
              })
            }
            className="flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-md bg-[#0B8CD0] text-white hover:bg-[#0977b3] whitespace-nowrap"
          >
            <Plus className="w-3.5 h-3.5" /> New KPI Workbook (Sheet)
          </button>
        </div>
      </div>

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800">
        {pending.map((d) => (
          <div key={d.id} className="p-4 flex flex-wrap items-center justify-between gap-3 text-xs">
            <div className="flex items-center gap-3 min-w-0">
              <KindIcon kind={d.kind} />
              <div className="min-w-0">
                <button onClick={() => onOpenDoc(d)} className="font-semibold text-[#170F42] dark:text-[#F4F1E8] hover:underline truncate block">
                  {d.title}
                </button>
                <div className="text-[11px] text-slate-500 tabular-nums">
                  {d.referenceNumber} · {d.department} · {d.moduleLink} · {d.status} · v{d.versionNumber}
                </div>
              </div>
            </div>
            <div className="flex items-center gap-1.5">
              <button onClick={() => onOpenDoc(d)} className="px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 whitespace-nowrap">
                Open {kindLabel(d.kind)}
              </button>
              {canApproveRole(actor.role) && (
                <>
                  <button onClick={() => act(d, 'Revision', 'revision_requested')} className="px-2.5 py-1.5 rounded border border-amber-300 text-amber-800 dark:text-amber-300 whitespace-nowrap">
                    Return
                  </button>
                  <button onClick={() => act(d, 'Approval', 'approved')} className="px-2.5 py-1.5 rounded bg-[#0B8CD0] text-white font-semibold whitespace-nowrap">
                    Approve
                  </button>
                </>
              )}
            </div>
          </div>
        ))}
        {pending.length === 0 && (
          <div className="p-8 text-center text-sm text-slate-500">No active documents awaiting executive action.</div>
        )}
      </div>
    </div>
  );
}

export function SecretaryDeskView({
  documents,
  correspondence,
  onOpenDoc,
  onCreateFromContext,
  onNavigate,
}: {
  documents: OfficeDocument[];
  correspondence: CorrespondenceItem[];
  onOpenDoc: (doc: OfficeDocument) => void;
  onCreateFromContext: (opts: CreateContextOptions) => Promise<OfficeDocument | null>;
  onNavigate: (sec: NavSection) => void;
}) {
  const quickActions = [
    {
      title: 'Official Institutional Letter',
      desc: 'Start on official letterhead with reference number and print margins.',
      templateId: 'tpl-official-letter',
      moduleLink: 'Correspondence' as ModuleLink,
      department: 'Administration & Secretariat',
    },
    {
      title: 'Internal Memorandum',
      desc: 'Prepare inter-departmental directives and policy reminders.',
      templateId: 'tpl-memo',
      moduleLink: 'Secretary Desk' as ModuleLink,
      department: 'Administration & Secretariat',
    },
    {
      title: 'Administrative Circular',
      desc: 'Draft institutional circulars ready for approval and PDF distribution.',
      templateId: 'tpl-circular',
      moduleLink: 'Secretary Desk' as ModuleLink,
      department: 'Administration & Secretariat',
    },
    {
      title: 'Meeting Minutes',
      desc: 'Capture attendance, resolutions, and action owners in Word.',
      templateId: 'tpl-minutes',
      moduleLink: 'Meetings' as ModuleLink,
      department: 'Administration & Secretariat',
    },
  ];

  const deskDocs = documents.filter(
    (d) => d.moduleLink === 'Secretary Desk' || d.moduleLink === 'Correspondence' || d.moduleLink === 'Meetings',
  );

  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Secretary Desk</h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
            Rapid drafting for official letters, memoranda, circulars, and minutes powered by CORTEXA Word.
          </p>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <button
            onClick={() => onNavigate('scan')}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-md bg-[#0B8CD0] text-white whitespace-nowrap"
          >
            <ScanText className="w-3.5 h-3.5" /> Scan Incoming Letter
          </button>
          <button
            onClick={() => onNavigate('correspondence')}
            className="px-3.5 py-2 text-xs font-medium rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#120C34] text-[#170F42] dark:text-[#F4F1E8] whitespace-nowrap"
          >
            Open Correspondence Register ({correspondence.length})
          </button>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
        {quickActions.map((qa) => (
          <div
            key={qa.title}
            className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#120C34] flex flex-col justify-between gap-3"
          >
            <div>
              <div className="flex items-center gap-1.5 text-[11px] font-medium text-[#0B8CD0]">
                <FileText className="w-3.5 h-3.5" /> CORTEXA Word
              </div>
              <h3 className="mt-1.5 text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">{qa.title}</h3>
              <p className="mt-1 text-xs text-slate-600 dark:text-slate-300">{qa.desc}</p>
            </div>
            <button
              onClick={() =>
                void onCreateFromContext({
                  kind: 'word',
                  title: qa.title,
                  moduleLink: qa.moduleLink,
                  department: qa.department,
                  templateId: qa.templateId,
                })
              }
              className="w-full py-2 text-xs font-semibold rounded bg-[#170F42] text-[#F4F1E8] hover:opacity-90"
            >
              Draft in Word
            </button>
          </div>
        ))}
      </div>

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 dark:border-slate-800">
          <h2 className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">Secretariat Working Records</h2>
        </div>
        <div className="divide-y divide-slate-100 dark:divide-slate-800 text-xs">
          {deskDocs.slice(0, 10).map((d) => (
            <div key={d.id} className="px-5 py-3 flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 min-w-0">
                <KindIcon kind={d.kind} />
                <div className="min-w-0">
                  <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8] truncate">{d.title}</div>
                  <div className="text-[11px] text-slate-500">{d.referenceNumber} · {d.moduleLink} · {d.status}</div>
                </div>
              </div>
              <button onClick={() => onOpenDoc(d)} className="text-[#0B8CD0] font-medium hover:underline whitespace-nowrap">
                Open {kindLabel(d.kind)}
              </button>
            </div>
          ))}
          {deskDocs.length === 0 && (
            <div className="p-8 text-center text-slate-500">Use any quick action above to create your first secretariat record.</div>
          )}
        </div>
      </div>
    </div>
  );
}

export function CorrespondenceView({
  actor,
  org,
  items,
  documents,
  onRefresh,
  onOpenDoc,
  onCreateFromContext,
  onDocCreated,
  onToast,
}: {
  actor: SessionActor;
  org: Organisation;
  items: CorrespondenceItem[];
  documents: OfficeDocument[];
  onRefresh: () => void;
  onOpenDoc: (doc: OfficeDocument) => void;
  onCreateFromContext: (opts: CreateContextOptions) => Promise<OfficeDocument | null>;
  onDocCreated: (doc: OfficeDocument, openNow?: boolean) => void;
  onToast: (msg: string) => void;
}) {
  const [direction, setDirection] = useState<'incoming' | 'outgoing'>('outgoing');
  const [subject, setSubject] = useState('');
  const [counterparty, setCounterparty] = useState('');
  const [department, setDepartment] = useState(DEPARTMENTS[1]);
  const [linkedDocId, setLinkedDocId] = useState('');
  const [showForm, setShowForm] = useState(false);
  const [showScanModal, setShowScanModal] = useState(false);

  const handleCreate = async () => {
    if (!subject.trim() || !counterparty.trim()) return;
    await createCorrespondence(actor, {
      orgId: org.id,
      direction,
      referenceNumber: `${org.code}/COR/${new Date().getFullYear()}/${Math.floor(100 + Math.random() * 899)}`,
      subject: subject.trim(),
      counterparty: counterparty.trim(),
      department,
      status: direction === 'incoming' ? 'Logged' : 'Draft Reply',
      linkedDocId: linkedDocId || undefined,
    });
    setSubject('');
    setCounterparty('');
    setLinkedDocId('');
    setShowForm(false);
    onToast('Correspondence record logged.');
    onRefresh();
  };

  const handleDraftReply = async (item: CorrespondenceItem) => {
    const created = await onCreateFromContext({
      kind: 'word',
      title: `Reply: ${item.subject}`,
      moduleLink: 'Correspondence',
      department: item.department,
      templateId: 'tpl-official-letter',
      summary: `Official reply to ${item.referenceNumber} (${item.counterparty}).`,
    });
    if (created) {
      await linkCorrespondenceDoc(actor, item.id, created.id, 'Draft Reply');
      onRefresh();
      onToast(`Linked Word reply ${created.referenceNumber} to ${item.referenceNumber}.`);
    }
  };

  const handleConvertLinkedToPdf = async (doc: OfficeDocument) => {
    try {
      const pdfDoc = await DocumentEngine.createPdfSnapshot(actor, org, doc);
      onDocCreated(pdfDoc, true);
      onToast(`Converted ${doc.referenceNumber} to PDF snapshot ${pdfDoc.referenceNumber}.`);
    } catch (e) {
      onToast(e instanceof Error ? e.message : 'PDF conversion failed.');
    }
  };

  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Correspondence Register</h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
            Official incoming and outgoing letters with direct CORTEXA Word drafting and PDF snapshot conversion.
          </p>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <button
            onClick={() => setShowScanModal(true)}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-md border border-[#0B8CD0] text-[#0B8CD0] hover:bg-[#0B8CD0]/10 whitespace-nowrap"
          >
            <ScanText className="w-3.5 h-3.5" /> Scan Letter (OCR)
          </button>
          <button
            onClick={() =>
              void onCreateFromContext({
                kind: 'word',
                title: 'Official Outgoing Letter',
                moduleLink: 'Correspondence',
                department: 'Administration & Secretariat',
                templateId: 'tpl-official-letter',
              })
            }
            className="px-3.5 py-2 text-xs font-semibold rounded-md bg-[#170F42] text-[#F4F1E8] whitespace-nowrap"
          >
            Compose in Word
          </button>
          <button onClick={() => setShowForm((v) => !v)} className="px-4 py-2 text-xs font-semibold rounded-md bg-[#0B8CD0] text-white whitespace-nowrap">
            Log Correspondence
          </button>
        </div>
      </div>

      {showForm && (
        <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg p-5 grid grid-cols-1 md:grid-cols-2 gap-3 text-xs">
          <select value={direction} onChange={(e) => setDirection(e.target.value as 'incoming' | 'outgoing')} className="px-3 py-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]">
            <option value="outgoing">Outgoing Letter</option>
            <option value="incoming">Incoming Letter</option>
          </select>
          <select value={department} onChange={(e) => setDepartment(e.target.value)} className="px-3 py-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]">
            {DEPARTMENTS.map((d) => <option key={d} value={d}>{d}</option>)}
          </select>
          <input value={subject} onChange={(e) => setSubject(e.target.value)} placeholder="Subject" className="px-3 py-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]" />
          <input value={counterparty} onChange={(e) => setCounterparty(e.target.value)} placeholder="Sender / Recipient organisation" className="px-3 py-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]" />
          <select value={linkedDocId} onChange={(e) => setLinkedDocId(e.target.value)} className="px-3 py-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] md:col-span-2">
            <option value="">Attach linked CORTEXA document (optional)</option>
            {documents.map((d) => <option key={d.id} value={d.id}>{d.referenceNumber} — {d.title} ({kindLabel(d.kind)})</option>)}
          </select>
          <div className="md:col-span-2 flex justify-end gap-2">
            <button onClick={() => setShowForm(false)} className="px-3 py-1.5 rounded border border-slate-300 dark:border-slate-700">Cancel</button>
            <button onClick={handleCreate} className="px-4 py-1.5 rounded bg-[#170F42] text-[#F4F1E8] font-semibold">Save Entry</button>
          </div>
        </div>
      )}

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-[#FAF9F5] dark:bg-[#170F42] border-b border-slate-200 dark:border-slate-800 text-slate-500">
              <tr>
                <th className="text-left px-4 py-2.5">Ref</th>
                <th className="text-left px-3 py-2.5">Direction</th>
                <th className="text-left px-3 py-2.5">Subject &amp; Counterparty</th>
                <th className="text-left px-3 py-2.5">Status</th>
                <th className="text-right px-4 py-2.5">Document Engine Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {items.map((item) => {
                const linked = documents.find((d) => d.id === item.linkedDocId);
                return (
                  <tr key={item.id}>
                    <td className="px-4 py-3 font-mono text-[11px] tabular-nums">{item.referenceNumber}</td>
                    <td className="px-3 py-3 capitalize">{item.direction}</td>
                    <td className="px-3 py-3">
                      <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{item.subject}</div>
                      <div className="text-[11px] text-slate-500">{item.counterparty} · {item.department}</div>
                    </td>
                    <td className="px-3 py-3">{item.status}</td>
                    <td className="px-4 py-3 text-right">
                      <div className="inline-flex items-center gap-2">
                        {linked ? (
                          <>
                            <button onClick={() => onOpenDoc(linked)} className="text-[#0B8CD0] font-medium hover:underline whitespace-nowrap">
                              Open {kindLabel(linked.kind)}
                            </button>
                            {linked.kind !== 'pdf' && (
                              <button
                                onClick={() => void handleConvertLinkedToPdf(linked)}
                                className="inline-flex items-center gap-1 px-2 py-1 rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                              >
                                <FileOutput className="w-3 h-3" /> Convert to PDF
                              </button>
                            )}
                          </>
                        ) : (
                          <button
                            onClick={() => void handleDraftReply(item)}
                            className="px-2.5 py-1 rounded bg-[#0B8CD0] text-white font-semibold hover:bg-[#0977b3] whitespace-nowrap"
                          >
                            Draft Reply in Word
                          </button>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })}
              {items.length === 0 && (
                <tr><td colSpan={5} className="p-8 text-center text-slate-500">No correspondence entries logged yet.</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
      <OcrCaptureModal
        open={showScanModal}
        mode="secretary"
        onClose={() => setShowScanModal(false)}
        onToast={onToast}
        onResult={async (res) => {
          const parsed = res.letter;
          const wordDoc = await createDocument(actor, {
            orgId: org.id,
            orgCode: org.code,
            kind: 'word',
            title: `Reply: ${parsed.subject}`,
            department: 'Administration & Secretariat',
            moduleLink: 'Correspondence',
            summary: `Draft reply from scanned incoming letter (${parsed.sender}).`,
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
          onRefresh();
          onDocCreated(wordDoc, true);
          onToast('Logged scanned letter & opened Word reply draft.');
        }}
      />
    </div>
  );
}

export function MeetingsView({
  documents,
  onOpenDoc,
  onCreateFromContext,
}: {
  documents: OfficeDocument[];
  onOpenDoc: (doc: OfficeDocument) => void;
  onCreateFromContext: (opts: CreateContextOptions) => Promise<OfficeDocument | null>;
}) {
  const meetingDocs = documents.filter((d) => d.moduleLink === 'Meetings');
  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Meetings &amp; Minutes</h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
            Draft structured agendas, resolutions, and action trackers directly inside the Central Document Engine.
          </p>
        </div>
        <div className="flex items-center gap-2">
          <button
            onClick={() =>
              void onCreateFromContext({
                kind: 'word',
                title: 'Committee Meeting Agenda',
                moduleLink: 'Meetings',
                department: 'Administration & Secretariat',
                summary: 'Structured agenda drafted in CORTEXA Word.',
              })
            }
            className="px-3.5 py-2 text-xs font-medium rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#120C34] whitespace-nowrap"
          >
            New Agenda (Word)
          </button>
          <button
            onClick={() =>
              void onCreateFromContext({
                kind: 'word',
                title: 'Official Meeting Minutes',
                moduleLink: 'Meetings',
                department: 'Administration & Secretariat',
                templateId: 'tpl-minutes',
              })
            }
            className="px-3.5 py-2 text-xs font-semibold rounded-md bg-[#0B8CD0] text-white whitespace-nowrap"
          >
            New Minutes (Word)
          </button>
        </div>
      </div>

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800 text-xs">
        {meetingDocs.map((d) => (
          <div key={d.id} className="p-4 flex items-center justify-between gap-3">
            <div className="flex items-center gap-3 min-w-0">
              <KindIcon kind={d.kind} />
              <div className="min-w-0">
                <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8] truncate">{d.title}</div>
                <div className="text-[11px] text-slate-500">{d.referenceNumber} · {d.status} · v{d.versionNumber}</div>
              </div>
            </div>
            <button onClick={() => onOpenDoc(d)} className="text-[#0B8CD0] font-medium hover:underline whitespace-nowrap">
              Open {kindLabel(d.kind)}
            </button>
          </div>
        ))}
        {meetingDocs.length === 0 && (
          <div className="p-8 text-center text-slate-500">No meeting agendas or minutes yet. Create one using the actions above.</div>
        )}
      </div>
    </div>
  );
}

export function FinanceView({
  actor,
  org,
  documents,
  onOpenDoc,
  onCreateFromContext,
  onDocCreated,
  onToast,
}: {
  actor: SessionActor;
  org: Organisation;
  documents: OfficeDocument[];
  onOpenDoc: (doc: OfficeDocument) => void;
  onCreateFromContext: (opts: CreateContextOptions) => Promise<OfficeDocument | null>;
  onDocCreated: (doc: OfficeDocument, openNow?: boolean) => void;
  onToast: (msg: string) => void;
}) {
  const finDocs = documents.filter((d) => d.moduleLink === 'Finance' || d.department === 'Finance & Accounts' || d.department === 'Procurement');
  const [showReceiptScan, setShowReceiptScan] = useState(false);

  const snapshotPdf = async (doc: OfficeDocument) => {
    try {
      const pdfDoc = await DocumentEngine.createPdfSnapshot(actor, org, doc);
      onDocCreated(pdfDoc, true);
      onToast(`Created PDF snapshot ${pdfDoc.referenceNumber}.`);
    } catch (e) {
      onToast(e instanceof Error ? e.message : 'PDF snapshot failed.');
    }
  };

  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Finance &amp; Procurement</h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
            Live budgets, variance models, and procurement registers powered by CORTEXA Sheet with one-click PDF snapshots.
          </p>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <button
            onClick={() => setShowReceiptScan(true)}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-md border border-emerald-600 text-emerald-700 dark:text-emerald-300 hover:bg-emerald-50 dark:hover:bg-emerald-950/30 whitespace-nowrap"
          >
            <ScanText className="w-3.5 h-3.5" /> Scan Receipt / Invoice
          </button>
          <button
            onClick={() =>
              void onCreateFromContext({
                kind: 'sheet',
                title: 'Departmental Budget Schedule',
                moduleLink: 'Finance',
                department: 'Finance & Accounts',
                templateId: 'tpl-budget',
              })
            }
            className="px-3.5 py-2 text-xs font-semibold rounded-md bg-[#0B8CD0] text-white whitespace-nowrap"
          >
            New Budget (Sheet)
          </button>
          <button
            onClick={() =>
              void onCreateFromContext({
                kind: 'sheet',
                title: 'Procurement Evaluation Register',
                moduleLink: 'Finance',
                department: 'Procurement',
                templateId: 'tpl-procurement',
              })
            }
            className="px-3.5 py-2 text-xs font-semibold rounded-md bg-[#170F42] text-[#F4F1E8] whitespace-nowrap"
          >
            New Procurement Register (Sheet)
          </button>
        </div>
      </div>

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800 text-xs">
        {finDocs.map((d) => (
          <div key={d.id} className="p-4 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-3 min-w-0">
              <KindIcon kind={d.kind} />
              <div className="min-w-0">
                <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8] truncate">{d.title}</div>
                <div className="text-[11px] text-slate-500">{d.referenceNumber} · {d.department} · {d.status} · v{d.versionNumber}</div>
              </div>
            </div>
            <div className="flex items-center gap-2">
              <button onClick={() => onOpenDoc(d)} className="text-[#0B8CD0] font-medium hover:underline whitespace-nowrap">
                Open {kindLabel(d.kind)}
              </button>
              {d.kind !== 'pdf' && (
                <button
                  onClick={() => void snapshotPdf(d)}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <FileOutput className="w-3 h-3" /> PDF Snapshot
                </button>
              )}
            </div>
          </div>
        ))}
        {finDocs.length === 0 && (
          <div className="p-8 text-center text-slate-500">No finance or procurement workbooks yet.</div>
        )}
      </div>
      <OcrCaptureModal
        open={showReceiptScan}
        mode="finance"
        onClose={() => setShowReceiptScan(false)}
        onToast={onToast}
        onInsertSheetWorkbook={async (wb, res) => {
          const sheetDoc = await createDocument(actor, {
            orgId: org.id,
            orgCode: org.code,
            kind: 'sheet',
            title: `${res.financial.vendor} (${res.financial.documentType})`,
            department: 'Finance & Accounts',
            moduleLink: 'Finance',
            summary: `OCR extracted ${res.financial.currencyCode} ${res.financial.total.toFixed(2)}`,
            bodyContent: JSON.stringify(wb || ocrFinanceToWorkbook(res.financial, res.tables, 'Scanned Receipt')),
          });
          onDocCreated(sheetDoc, true);
          onToast(`Created Finance workbook ${sheetDoc.referenceNumber} from scanned ${res.financial.documentType}.`);
        }}
      />
    </div>
  );
}

export function ReportsView({
  actor,
  org,
  documents,
  onOpenDoc,
  onCreateFromContext,
  onDocCreated,
  onToast,
}: {
  actor: SessionActor;
  org: Organisation;
  documents: OfficeDocument[];
  onOpenDoc: (doc: OfficeDocument) => void;
  onCreateFromContext: (opts: CreateContextOptions) => Promise<OfficeDocument | null>;
  onDocCreated: (doc: OfficeDocument, openNow?: boolean) => void;
  onToast: (msg: string) => void;
}) {
  const reportDocs = documents.filter((d) => d.moduleLink === 'Reports');

  const exportPdfRecord = async (doc: OfficeDocument) => {
    try {
      const pdfDoc = await DocumentEngine.createPdfSnapshot(actor, org, doc);
      onDocCreated(pdfDoc, true);
      onToast(`Created report PDF record ${pdfDoc.referenceNumber}.`);
    } catch (e) {
      onToast(e instanceof Error ? e.message : 'PDF export failed.');
    }
  };

  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Institutional Reports</h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
            Combine narrative reports in CORTEXA Word, analytical schedules in CORTEXA Sheet, and immutable PDF packs.
          </p>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <button
            onClick={() =>
              void onCreateFromContext({
                kind: 'word',
                title: 'Quarterly Narrative Report',
                moduleLink: 'Reports',
                department: 'Executive Office',
                summary: 'Narrative institutional report authored in CORTEXA Word.',
              })
            }
            className="px-3.5 py-2 text-xs font-semibold rounded-md bg-[#170F42] text-[#F4F1E8] whitespace-nowrap"
          >
            New Narrative Report (Word)
          </button>
          <button
            onClick={() =>
              void onCreateFromContext({
                kind: 'sheet',
                title: 'Risk & Compliance Matrix',
                moduleLink: 'Reports',
                department: 'Audit & Risk',
                templateId: 'tpl-risk',
              })
            }
            className="px-3.5 py-2 text-xs font-semibold rounded-md bg-[#0B8CD0] text-white whitespace-nowrap"
          >
            New Analytical Report (Sheet)
          </button>
        </div>
      </div>

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800 text-xs">
        {reportDocs.map((d) => (
          <div key={d.id} className="p-4 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-3 min-w-0">
              <KindIcon kind={d.kind} />
              <div className="min-w-0">
                <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8] truncate">{d.title}</div>
                <div className="text-[11px] text-slate-500">{d.referenceNumber} · {d.department} · {d.status}</div>
              </div>
            </div>
            <div className="flex items-center gap-2">
              <button onClick={() => onOpenDoc(d)} className="text-[#0B8CD0] font-medium hover:underline whitespace-nowrap">
                Open {kindLabel(d.kind)}
              </button>
              {d.kind !== 'pdf' && (
                <button
                  onClick={() => void exportPdfRecord(d)}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                >
                  <FileOutput className="w-3 h-3" /> Export PDF Record
                </button>
              )}
            </div>
          </div>
        ))}
        {reportDocs.length === 0 && (
          <div className="p-8 text-center text-slate-500">No reports created yet.</div>
        )}
      </div>
    </div>
  );
}

export function ConnectView({
  org,
  documents,
  onOpenDoc,
  onImportFile,
  onNavigate,
}: {
  org: Organisation;
  documents: OfficeDocument[];
  onOpenDoc: (doc: OfficeDocument) => void;
  onImportFile: (file: File, moduleLink?: ModuleLink) => Promise<void>;
  onNavigate: (sec: NavSection) => void;
}) {
  const sharedRecords = documents.filter((d) => d.moduleLink === 'CORTEXA Connect' || d.collaboratorIds.length > 1);
  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">CORTEXA Connect</h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
            Controlled external collaboration boundary. External packages are imported through the Central Document Engine with security sanitization.
          </p>
        </div>
        <div className="flex items-center gap-2">
          <ImportFileButton label="Import External Package" onImportFile={(f) => onImportFile(f, 'CORTEXA Connect')} />
          <button
            onClick={() => onNavigate('integrations')}
            className="px-3.5 py-2 text-xs font-medium rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#120C34] whitespace-nowrap"
          >
            Manage Policy
          </button>
        </div>
      </div>

      <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#120C34] text-xs space-y-1.5">
        <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">
          Organisation External Sharing Policy: {org.externalSharingAllowed ? 'Enabled (Restricted per Document)' : 'Disabled (Internal Only)'}
        </div>
        <p className="text-slate-600 dark:text-slate-300">
          {org.externalSharingAllowed
            ? 'Only explicitly designated collaborators may access shared records. Live third-party link sharing and server-side OAuth bridges require backend deployment.'
            : 'External sharing is blocked at the organisation level. Enable it in Integration Hub only after institutional governance review.'}
        </p>
      </div>

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800 text-xs">
        {sharedRecords.map((d) => (
          <div key={d.id} className="p-4 flex items-center justify-between gap-3">
            <div className="flex items-center gap-3 min-w-0">
              <KindIcon kind={d.kind} />
              <div className="min-w-0">
                <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8] truncate">{d.title}</div>
                <div className="text-[11px] text-slate-500">
                  {d.referenceNumber} · {d.collaboratorIds.length} scoped collaborator(s) · {d.status}
                </div>
              </div>
            </div>
            <button onClick={() => onOpenDoc(d)} className="text-[#0B8CD0] font-medium hover:underline whitespace-nowrap">
              Open {kindLabel(d.kind)}
            </button>
          </div>
        ))}
        {sharedRecords.length === 0 && (
          <div className="p-8 text-center text-slate-500">No external packages imported or collaborator-shared records yet.</div>
        )}
      </div>
    </div>
  );
}

export function ApprovalsQueueView({
  actor,
  documents,
  onOpenDoc,
  onDocUpdated,
  onToast,
}: {
  actor: SessionActor;
  documents: OfficeDocument[];
  onOpenDoc: (doc: OfficeDocument) => void;
  onDocUpdated: (next: OfficeDocument) => void;
  onToast: (msg: string) => void;
}) {
  const queue = documents.filter((d) => !d.isArchived);

  const act = async (doc: OfficeDocument, to: LifecycleStatus, decision: 'approved' | 'revision_requested' | 'archived') => {
    const next = await transitionDocumentStatus(actor, doc, to, decision, `Actioned from Approvals Queue`);
    onDocUpdated(next);
    onToast(`${doc.referenceNumber} moved to ${to}.`);
  };

  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div>
        <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Approvals &amp; Workflow Queue</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
          Progress records across Draft → Internal Review → Revision → Approval → Finalisation → Distribution → Archive.
        </p>
      </div>
      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800">
        {queue.map((d) => (
          <div key={d.id} className="p-4 flex flex-wrap items-center justify-between gap-3 text-xs">
            <div className="flex items-center gap-3 min-w-0">
              <KindIcon kind={d.kind} />
              <div className="min-w-0">
                <button onClick={() => onOpenDoc(d)} className="font-semibold text-[#170F42] dark:text-[#F4F1E8] hover:underline truncate block">
                  {d.title}
                </button>
                <div className="text-[11px] text-slate-500 tabular-nums">
                  {d.referenceNumber} · {d.department} · {d.status} · v{d.versionNumber}
                </div>
              </div>
            </div>
            <div className="flex items-center gap-1.5">
              <button onClick={() => onOpenDoc(d)} className="px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700">Open</button>
              {canApproveRole(actor.role) ? (
                <>
                  <button onClick={() => act(d, 'Revision', 'revision_requested')} className="px-2.5 py-1.5 rounded border border-amber-300 text-amber-800 dark:text-amber-300">Return</button>
                  <button onClick={() => act(d, 'Approval', 'approved')} className="px-2.5 py-1.5 rounded bg-[#0B8CD0] text-white font-semibold">Approve</button>
                  <button onClick={() => act(d, 'Archive', 'archived')} className="px-2.5 py-1.5 rounded bg-[#170F42] text-[#F4F1E8] font-medium">Archive</button>
                </>
              ) : (
                <span className="text-[11px] text-slate-500">Approver role required</span>
              )}
            </div>
          </div>
        ))}
        {queue.length === 0 && <div className="p-8 text-center text-sm text-slate-500">All records are currently archived.</div>}
      </div>
    </div>
  );
}

export function ArchiveView({
  actor,
  orgId,
  documents,
  onOpenDoc,
  onImportFile,
  onDeleted,
  onToast,
}: {
  actor: SessionActor;
  orgId: string;
  documents: OfficeDocument[];
  onOpenDoc: (doc: OfficeDocument) => void;
  onImportFile: (file: File, moduleLink?: ModuleLink) => Promise<void>;
  onDeleted: (id: string) => void;
  onToast: (msg: string) => void;
}) {
  const [search, setSearch] = useState('');
  const [kindFilter, setKindFilter] = useState<'all' | DocumentKind>('all');
  const [archivedOnly, setArchivedOnly] = useState(false);

  const filtered = documents.filter((d) => {
    if (kindFilter !== 'all' && d.kind !== kindFilter) return false;
    if (archivedOnly && !d.isArchived) return false;
    if (search.trim()) {
      const q = search.toLowerCase();
      return d.title.toLowerCase().includes(q) || d.referenceNumber.toLowerCase().includes(q) || d.department.toLowerCase().includes(q);
    }
    return true;
  });

  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Documents &amp; Institutional Archive</h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
            Central repository across CORTEXA Word, Sheet, and PDF with retention metadata and tamper-locked archived states.
          </p>
        </div>
        <ImportFileButton label="Import to Repository" onImportFile={(f) => onImportFile(f, 'Archive')} />
      </div>

      <div className="flex flex-wrap items-center gap-3 text-xs">
        <div className="flex items-center gap-2 px-3 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#120C34] flex-1 min-w-[220px]">
          <Search className="w-4 h-4 text-slate-400" />
          <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search title, reference, or department..." className="flex-1 bg-transparent focus:outline-none" />
        </div>
        <div className="flex items-center gap-1 p-1 rounded-md bg-slate-200/70 dark:bg-[#170F42]">
          {(['all', 'word', 'sheet', 'pdf'] as const).map((k) => (
            <button
              key={k}
              onClick={() => setKindFilter(k)}
              className={`px-3 py-1 rounded capitalize font-medium ${kindFilter === k ? 'bg-white dark:bg-[#0B081F] text-[#170F42] dark:text-[#F4F1E8]' : 'text-slate-600 dark:text-slate-300'}`}
            >
              {k}
            </button>
          ))}
        </div>
        <label className="flex items-center gap-1.5 text-slate-700 dark:text-slate-300">
          <input type="checkbox" checked={archivedOnly} onChange={(e) => setArchivedOnly(e.target.checked)} />
          Archived only
        </label>
      </div>

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden">
        <table className="w-full text-xs">
          <thead className="bg-[#FAF9F5] dark:bg-[#170F42] border-b border-slate-200 dark:border-slate-800 text-slate-500">
            <tr>
              <th className="text-left px-4 py-2.5">Title</th>
              <th className="text-left px-3 py-2.5">Reference</th>
              <th className="text-left px-3 py-2.5">Department</th>
              <th className="text-left px-3 py-2.5">Status</th>
              <th className="text-right px-4 py-2.5">Actions</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
            {filtered.map((d) => (
              <tr key={d.id} className="hover:bg-slate-50 dark:hover:bg-slate-900/40">
                <td className="px-4 py-3">
                  <div className="flex items-center gap-2">
                    <KindIcon kind={d.kind} />
                    <span className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{d.title}</span>
                    {d.isArchived && <Lock className="w-3 h-3 text-amber-600" aria-label="Archived lock" />}
                  </div>
                </td>
                <td className="px-3 py-3 font-mono text-[11px] tabular-nums">{d.referenceNumber}</td>
                <td className="px-3 py-3 text-slate-600 dark:text-slate-300">{d.department}</td>
                <td className="px-3 py-3">{d.status} · {d.retentionYears}y</td>
                <td className="px-4 py-3 text-right space-x-2">
                  <button onClick={() => onOpenDoc(d)} className="text-[#0B8CD0] font-medium hover:underline">Open</button>
                  {canDeleteDocument(actor, orgId, d) && (
                    <button
                      onClick={async () => {
                        await deleteDocument(actor, d.id);
                        onDeleted(d.id);
                        onToast(`Deleted "${d.title}".`);
                      }}
                      className="text-slate-400 hover:text-rose-600"
                      title="Delete unarchived record"
                    >
                      <Trash2 className="w-3.5 h-3.5 inline" />
                    </button>
                  )}
                </td>
              </tr>
            ))}
            {filtered.length === 0 && (
              <tr><td colSpan={5} className="p-8 text-center text-slate-500">No documents match the current filters.</td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}

export function TemplatesGallery({ onUseTemplate }: { onUseTemplate: (tpl: OfficeTemplate) => void }) {
  const [filter, setFilter] = useState<'all' | 'word' | 'sheet'>('all');
  const shown = OFFICE_TEMPLATES.filter((t) => filter === 'all' || t.kind === filter);
  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Institutional Template Library</h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
            Pre-configured Word letterheads, memoranda, minutes, budgets, procurement registers, and risk matrices.
          </p>
        </div>
        <div className="flex items-center gap-1 p-1 rounded-md bg-slate-200/70 dark:bg-[#170F42] text-xs">
          {(['all', 'word', 'sheet'] as const).map((k) => (
            <button key={k} onClick={() => setFilter(k)} className={`px-3 py-1.5 rounded capitalize font-medium ${filter === k ? 'bg-white dark:bg-[#0B081F]' : 'text-slate-600 dark:text-slate-300'}`}>
              {k}
            </button>
          ))}
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
        {shown.map((tpl) => (
          <div key={tpl.id} className="p-5 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#120C34] flex flex-col justify-between gap-4">
            <div>
              <div className="text-[11px] font-medium text-slate-500 flex items-center gap-1.5">
                <KindIcon kind={tpl.kind} className="w-3.5 h-3.5" />
                <span>{tpl.kind === 'word' ? 'CORTEXA Word' : 'CORTEXA Sheet'} · {tpl.category}</span>
              </div>
              <h3 className="mt-2 text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">{tpl.title}</h3>
              <p className="mt-1 text-xs text-slate-600 dark:text-slate-300 leading-relaxed">{tpl.description}</p>
            </div>
            <button
              onClick={() => onUseTemplate(tpl)}
              className="w-full py-2 text-xs font-semibold rounded bg-[#170F42] text-[#F4F1E8] hover:opacity-90"
            >
              Use Template
            </button>
          </div>
        ))}
      </div>
    </div>
  );
}

export function GovernanceView({ actor, org }: { actor: SessionActor; org: Organisation }) {
  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-6">
      <div>
        <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Architecture, Security &amp; Licensing</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
          Transparent status inventory of single-session identity inheritance, commercial licensing, and backend security posture.
        </p>
      </div>

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg p-5 space-y-2 text-xs">
        <h2 className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">Active Single Sign-On Identity (Inherited Across Word, Sheet &amp; PDF)</h2>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-3 pt-1">
          <div><div className="text-slate-500">User Identity</div><div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{actor.displayName}</div></div>
          <div><div className="text-slate-500">Role / Department</div><div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{actor.role} · {actor.department}</div></div>
          <div><div className="text-slate-500">Organisation</div><div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{org.name} ({org.code})</div></div>
          <div><div className="text-slate-500">Session Source</div><div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{actor.mode === 'firebase' ? 'Firebase Auth (SSO)' : 'Local Sandbox Only'}</div></div>
        </div>
        <p className="text-[11px] text-slate-500 pt-1">
          Document ownership, versions, approvals, and audit trails bind directly to UID <span className="font-mono">{actor.uid}</span>. No separate editor login or duplicate user registry exists.
        </p>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
        <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#120C34]">
          <div className="flex items-center gap-2 font-semibold text-[#170F42] dark:text-[#F4F1E8]"><ShieldCheck className="w-4 h-4 text-[#0B8CD0]" /> Tenant Isolation</div>
          <p className="mt-1.5 text-slate-600 dark:text-slate-300 leading-relaxed">
            Firestore rules enforce organisation membership checks, owner/collaborator query scoping, verified-email writes, and split-collection PII isolation.
          </p>
        </div>
        <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#120C34]">
          <div className="flex items-center gap-2 font-semibold text-[#170F42] dark:text-[#F4F1E8]"><Archive className="w-4 h-4 text-[#0B8CD0]" /> Active Persistence Mode</div>
          <p className="mt-1.5 text-slate-600 dark:text-slate-300 leading-relaxed">
            {actor.mode === 'firebase'
              ? 'Connected to live Firebase Firestore & Google Authentication with deployed Eight-Pillar security rules.'
              : 'Running in Local Offline Sandbox (browser localStorage only). Sign in with Google for Firestore cloud persistence.'}
          </p>
        </div>
        <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#120C34]">
          <div className="flex items-center gap-2 font-semibold text-[#170F42] dark:text-[#F4F1E8]"><Lock className="w-4 h-4 text-[#0B8CD0]" /> Known Production Gaps</div>
          <p className="mt-1.5 text-slate-600 dark:text-slate-300 leading-relaxed">
            Real-time multi-cursor CRDT sync, server-side OAuth tokens for MS365/Google Drive, and HSM cryptographic PDF signatures require dedicated server infrastructure.
          </p>
        </div>
      </div>

      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 dark:border-slate-800">
          <h2 className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">Engine Selection &amp; Licensing Inventory</h2>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-[#FAF9F5] dark:bg-[#170F42] border-b border-slate-200 dark:border-slate-800 text-slate-500">
              <tr>
                <th className="text-left px-4 py-2.5">Component</th>
                <th className="text-left px-3 py-2.5">Module</th>
                <th className="text-left px-3 py-2.5">License</th>
                <th className="text-left px-4 py-2.5">Purpose</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {ENGINE_LICENSES.map((item) => (
                <tr key={item.name}>
                  <td className="px-4 py-2.5 font-mono text-[11px] font-semibold text-[#170F42] dark:text-[#F4F1E8]">{item.name}</td>
                  <td className="px-3 py-2.5 text-slate-600 dark:text-slate-300">{item.module}</td>
                  <td className="px-3 py-2.5 font-medium text-emerald-700 dark:text-emerald-400">{item.license}</td>
                  <td className="px-4 py-2.5 text-slate-600 dark:text-slate-300">{item.purpose}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
