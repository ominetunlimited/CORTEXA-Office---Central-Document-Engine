import { useEffect, useState } from 'react';
import { diffWords } from 'diff';
import {
  CheckCircle2,
  Clock,
  GitCompare,
  History,
  Lock,
  MessageSquare,
  RotateCcw,
  Send,
  ShieldCheck,
  X,
} from 'lucide-react';
import {
  addComment,
  listApprovals,
  listAuditEvents,
  listComments,
  listVersions,
  toggleCommentResolved,
  transitionDocumentStatus,
} from '../../services/documentService';
import {
  DocumentApproval,
  DocumentAuditEvent,
  DocumentComment,
  DocumentVersion,
  LIFECYCLE_ORDER,
  LifecycleStatus,
  OfficeDocument,
  SessionActor,
} from '../../types/office';
import { stripHtmlToText } from '../../lib/wordInterop';

interface Props {
  actor: SessionActor;
  doc: OfficeDocument;
  open: boolean;
  onClose: () => void;
  onDocUpdated: (next: OfficeDocument) => void;
  onRestoreVersion: (bodyContent: string, label: string) => void;
  onSaveSnapshot: (label: string) => Promise<void>;
  onToast: (msg: string) => void;
}

type Tab = 'comments' | 'versions' | 'workflow' | 'audit';

export function LifecyclePanel({
  actor,
  doc,
  open,
  onClose,
  onDocUpdated,
  onRestoreVersion,
  onSaveSnapshot,
  onToast,
}: Props) {
  const [tab, setTab] = useState<Tab>('comments');
  const [comments, setComments] = useState<DocumentComment[]>([]);
  const [versions, setVersions] = useState<DocumentVersion[]>([]);
  const [approvals, setApprovals] = useState<DocumentApproval[]>([]);
  const [audit, setAudit] = useState<DocumentAuditEvent[]>([]);
  const [loading, setLoading] = useState(false);

  // comment form
  const [commentText, setCommentText] = useState('');
  const [visibility, setVisibility] = useState<'internal' | 'external'>('internal');
  const [cmtKind, setCmtKind] = useState<'comment' | 'suggestion'>('comment');
  const [anchorRef, setAnchorRef] = useState('');

  // version form & diff
  const [snapLabel, setSnapLabel] = useState('');
  const [compareA, setCompareA] = useState<string>('');
  const [compareB, setCompareB] = useState<string>('');

  // workflow form
  const [workflowNote, setWorkflowNote] = useState('');

  const refresh = async () => {
    setLoading(true);
    try {
      const [c, v, a, l] = await Promise.all([
        listComments(actor, doc.id),
        listVersions(actor, doc.id),
        listApprovals(actor, doc.id),
        listAuditEvents(actor, doc.id),
      ]);
      setComments(c);
      setVersions(v);
      setApprovals(a);
      setAudit(l);
      if (v.length >= 2 && !compareA && !compareB) {
        setCompareA(v[1].id);
        setCompareB(v[0].id);
      }
    } catch (e) {
      onToast(`Unable to load lifecycle history: ${e instanceof Error ? e.message : 'Error'}`);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (open && doc.id) {
      void refresh();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, doc.id, doc.versionNumber, doc.status]);

  if (!open) return null;

  const handleAddComment = async () => {
    if (!commentText.trim()) return;
    await addComment(actor, doc.id, doc.orgId, {
      text: commentText,
      anchorRef,
      visibility,
      kind: cmtKind,
    });
    setCommentText('');
    setAnchorRef('');
    onToast(`${visibility === 'internal' ? 'Internal' : 'External'} ${cmtKind} saved.`);
    void refresh();
  };

  const handleResolve = async (id: string, resolved: boolean) => {
    await toggleCommentResolved(actor, doc.id, id, !resolved);
    void refresh();
  };

  const handleSnapshot = async () => {
    const label = snapLabel.trim() || `Checkpoint v${doc.versionNumber + 1}`;
    await onSaveSnapshot(label);
    setSnapLabel('');
    void refresh();
  };

  const handleTransition = async (toStatus: LifecycleStatus, decision: DocumentApproval['decision']) => {
    try {
      const updated = await transitionDocumentStatus(actor, doc, toStatus, decision, workflowNote);
      setWorkflowNote('');
      onDocUpdated(updated);
      onToast(`Status updated to ${toStatus}.`);
      void refresh();
    } catch (e) {
      onToast(`Workflow transition denied: ${e instanceof Error ? e.message : 'Error'}`);
    }
  };

  const verA = versions.find((v) => v.id === compareA);
  const verB = versions.find((v) => v.id === compareB);
  const diffParts = (() => {
    if (!verA || !verB) return [];
    const extractReadable = (raw: string) => {
      try {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed.html === 'string') return stripHtmlToText(parsed.html);
        if (parsed && Array.isArray(parsed.sheets)) {
          return parsed.sheets
            .map((s: { name: string; cells: Record<string, string> }) => `[${s.name}] ${Object.entries(s.cells).map(([k, v]) => `${k}=${v}`).join(', ')}`)
            .join('\n');
        }
      } catch {
        // plain string
      }
      return raw.slice(0, 8000);
    };
    return diffWords(extractReadable(verA.bodyContent), extractReadable(verB.bodyContent)).slice(0, 200);
  })();

  const statusIdx = LIFECYCLE_ORDER.indexOf(doc.status);

  return (
    <aside className="no-print w-full sm:w-[370px] shrink-0 border-l border-slate-200 dark:border-slate-800 bg-white dark:bg-[#120C34] flex flex-col h-full">
      <div className="flex items-center justify-between px-4 py-3 border-b border-slate-200 dark:border-slate-800">
        <div>
          <h3 className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">Lifecycle &amp; Review</h3>
          <p className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
            {doc.referenceNumber} · v{doc.versionNumber} · {doc.status}
          </p>
        </div>
        <button
          onClick={onClose}
          className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500"
          aria-label="Close lifecycle panel"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      <div className="grid grid-cols-4 border-b border-slate-200 dark:border-slate-800 text-xs font-medium">
        {(
          [
            ['comments', 'Comments', MessageSquare],
            ['versions', 'Versions', History],
            ['workflow', 'Workflow', ShieldCheck],
            ['audit', 'Audit', Clock],
          ] as const
        ).map(([key, label, Icon]) => (
          <button
            key={key}
            onClick={() => setTab(key)}
            className={`flex items-center justify-center gap-1 py-2.5 border-b-2 transition-colors whitespace-nowrap ${
              tab === key
                ? 'border-[#0B8CD0] text-[#0B8CD0] dark:text-[#05E1F7] dark:border-[#05E1F7]'
                : 'border-transparent text-slate-500 hover:text-[#170F42] dark:hover:text-slate-200'
            }`}
          >
            <Icon className="w-3.5 h-3.5" />
            <span>{label}</span>
          </button>
        ))}
      </div>

      <div className="flex-1 overflow-y-auto p-4 space-y-4">
        {loading && <p className="text-xs text-slate-500">Refreshing records...</p>}

        {tab === 'comments' && (
          <>
            <div className="space-y-2 pb-4 border-b border-slate-200 dark:border-slate-800">
              <div className="flex gap-2">
                <select
                  value={visibility}
                  onChange={(e) => setVisibility(e.target.value as 'internal' | 'external')}
                  className="flex-1 text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] px-2 py-1.5 text-[#170F42] dark:text-[#F4F1E8]"
                >
                  <option value="internal">Internal Only</option>
                  <option value="external">External Visible</option>
                </select>
                <select
                  value={cmtKind}
                  onChange={(e) => setCmtKind(e.target.value as 'comment' | 'suggestion')}
                  className="flex-1 text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] px-2 py-1.5 text-[#170F42] dark:text-[#F4F1E8]"
                >
                  <option value="comment">Comment</option>
                  <option value="suggestion">Suggestion</option>
                </select>
              </div>
              <input
                value={anchorRef}
                onChange={(e) => setAnchorRef(e.target.value)}
                placeholder="Anchor (e.g. Section 2 or Cell D4)"
                className="w-full text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] px-2.5 py-1.5 text-[#170F42] dark:text-[#F4F1E8]"
              />
              <textarea
                rows={3}
                value={commentText}
                onChange={(e) => setCommentText(e.target.value)}
                placeholder="Write a review comment or suggested change..."
                className="w-full text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] px-2.5 py-2 text-[#170F42] dark:text-[#F4F1E8]"
              />
              <button
                onClick={handleAddComment}
                disabled={!commentText.trim()}
                className="w-full flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold rounded bg-[#0B8CD0] text-white hover:bg-[#0977b3] disabled:opacity-40"
              >
                <Send className="w-3.5 h-3.5" />
                Post {cmtKind === 'suggestion' ? 'Suggestion' : 'Comment'}
              </button>
            </div>

            {comments.length === 0 ? (
              <p className="text-xs text-slate-500">No comments or suggestions yet.</p>
            ) : (
              <div className="space-y-3">
                {comments.map((c) => (
                  <div
                    key={c.id}
                    className={`p-3 rounded border text-xs ${
                      c.resolved
                        ? 'border-slate-200 dark:border-slate-800 opacity-65'
                        : 'border-slate-200 dark:border-slate-700 bg-[#FAF9F5] dark:bg-[#170F42]'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2 text-[11px] text-slate-500 dark:text-slate-400">
                      <span className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{c.authorName}</span>
                      <span className="capitalize">
                        {c.visibility} · {c.kind}
                      </span>
                    </div>
                    {c.anchorRef && <p className="mt-1 text-[11px] text-[#0B8CD0] dark:text-[#05E1F7]">{c.anchorRef}</p>}
                    <p className="mt-1.5 text-slate-700 dark:text-slate-200 leading-relaxed">{c.text}</p>
                    <div className="mt-2 flex items-center justify-between text-[11px] text-slate-400">
                      <span className="tabular-nums">{new Date(c.createdAt).toLocaleString()}</span>
                      <button
                        onClick={() => handleResolve(c.id, c.resolved)}
                        className="text-[#0B8CD0] hover:underline font-medium"
                      >
                        {c.resolved ? 'Reopen' : 'Resolve'}
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </>
        )}

        {tab === 'versions' && (
          <>
            {!doc.isArchived && !doc.isLocked && (
              <div className="flex gap-2 pb-3 border-b border-slate-200 dark:border-slate-800">
                <input
                  value={snapLabel}
                  onChange={(e) => setSnapLabel(e.target.value)}
                  placeholder="Snapshot label (optional)"
                  className="flex-1 text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] px-2.5 py-1.5 text-[#170F42] dark:text-[#F4F1E8]"
                />
                <button
                  onClick={handleSnapshot}
                  className="px-3 py-1.5 text-xs font-semibold rounded bg-[#170F42] dark:bg-[#0B8CD0] text-[#F4F1E8] whitespace-nowrap"
                >
                  Save Version
                </button>
              </div>
            )}

            <div className="space-y-2">
              {versions.map((v) => (
                <div key={v.id} className="p-2.5 rounded border border-slate-200 dark:border-slate-700 bg-[#FAF9F5] dark:bg-[#170F42] text-xs">
                  <div className="flex items-center justify-between">
                    <span className="font-semibold text-[#170F42] dark:text-[#F4F1E8] tabular-nums">
                      v{v.versionNumber} — {v.label}
                    </span>
                    {!doc.isArchived && !doc.isLocked && (
                      <button
                        onClick={() => onRestoreVersion(v.bodyContent, v.label)}
                        className="flex items-center gap-1 text-[#0B8CD0] hover:underline font-medium"
                      >
                        <RotateCcw className="w-3 h-3" />
                        Restore
                      </button>
                    )}
                  </div>
                  <p className="mt-1 text-[11px] text-slate-500 dark:text-slate-400 tabular-nums">
                    {v.authorName} · {new Date(v.createdAt).toLocaleString()}
                  </p>
                </div>
              ))}
              {versions.length === 0 && <p className="text-xs text-slate-500">No saved snapshots yet.</p>}
            </div>

            {versions.length >= 2 && (
              <div className="pt-3 border-t border-slate-200 dark:border-slate-800 space-y-2">
                <div className="flex items-center gap-1.5 text-xs font-semibold text-[#170F42] dark:text-[#F4F1E8]">
                  <GitCompare className="w-3.5 h-3.5 text-[#0B8CD0]" />
                  Version Comparison
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <select
                    value={compareA}
                    onChange={(e) => setCompareA(e.target.value)}
                    className="text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] px-2 py-1"
                  >
                    {versions.map((v) => (
                      <option key={v.id} value={v.id}>v{v.versionNumber} ({v.label})</option>
                    ))}
                  </select>
                  <select
                    value={compareB}
                    onChange={(e) => setCompareB(e.target.value)}
                    className="text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] px-2 py-1"
                  >
                    {versions.map((v) => (
                      <option key={v.id} value={v.id}>v{v.versionNumber} ({v.label})</option>
                    ))}
                  </select>
                </div>
                <div className="max-h-48 overflow-y-auto p-2.5 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-[#0B081F] text-xs leading-relaxed font-mono">
                  {diffParts.map((part, idx) => (
                    <span
                      key={idx}
                      className={
                        part.added
                          ? 'bg-emerald-100 text-emerald-900 dark:bg-emerald-900/50 dark:text-emerald-200'
                          : part.removed
                            ? 'bg-rose-100 text-rose-900 line-through dark:bg-rose-900/50 dark:text-rose-200'
                            : 'text-slate-600 dark:text-slate-300'
                      }
                    >
                      {part.value}
                    </span>
                  ))}
                </div>
              </div>
            )}
          </>
        )}

        {tab === 'workflow' && (
          <div className="space-y-4">
            <div className="space-y-1.5">
              {LIFECYCLE_ORDER.map((stage, i) => (
                <div
                  key={stage}
                  className={`flex items-center justify-between px-3 py-2 rounded text-xs border ${
                    i === statusIdx
                      ? 'border-[#0B8CD0] bg-[#0B8CD0]/10 font-semibold text-[#170F42] dark:text-[#F4F1E8]'
                      : i < statusIdx
                        ? 'border-transparent bg-slate-100 dark:bg-slate-800/60 text-slate-600 dark:text-slate-300'
                        : 'border-transparent text-slate-400'
                  }`}
                >
                  <span>{i + 1}. {stage}</span>
                  {i < statusIdx && <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" />}
                  {stage === 'Archive' && doc.isArchived && <Lock className="w-3.5 h-3.5 text-amber-600" />}
                </div>
              ))}
            </div>

            {doc.isArchived ? (
              <div className="p-3 rounded border border-amber-300 dark:border-amber-700 bg-amber-50 dark:bg-amber-950/30 text-xs text-amber-900 dark:text-amber-200">
                This record is archived and locked for {doc.retentionYears}-year retention. Routine edits are disabled by policy and Firestore rules.
              </div>
            ) : (
              <div className="space-y-2 pt-2 border-t border-slate-200 dark:border-slate-800">
                <textarea
                  rows={2}
                  value={workflowNote}
                  onChange={(e) => setWorkflowNote(e.target.value)}
                  placeholder="Approval or revision note..."
                  className="w-full text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] px-2.5 py-2"
                />
                <div className="grid grid-cols-2 gap-2">
                  <button
                    onClick={() => handleTransition('Internal Review', 'submitted')}
                    className="px-2.5 py-2 text-xs font-medium rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    Submit Review
                  </button>
                  <button
                    onClick={() => handleTransition('Revision', 'revision_requested')}
                    className="px-2.5 py-2 text-xs font-medium rounded border border-amber-300 text-amber-800 dark:text-amber-300 hover:bg-amber-50 dark:hover:bg-amber-950/40"
                  >
                    Request Revision
                  </button>
                  <button
                    onClick={() => handleTransition('Approval', 'approved')}
                    className="px-2.5 py-2 text-xs font-semibold rounded bg-[#0B8CD0] text-white hover:bg-[#0977b3]"
                  >
                    Approve
                  </button>
                  <button
                    onClick={() => handleTransition('Finalisation', 'approved')}
                    className="px-2.5 py-2 text-xs font-semibold rounded bg-[#170F42] text-[#F4F1E8] hover:opacity-90"
                  >
                    Finalise &amp; Lock
                  </button>
                  <button
                    onClick={() => handleTransition('Distribution', 'distributed')}
                    className="px-2.5 py-2 text-xs font-medium rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    Distribute
                  </button>
                  <button
                    onClick={() => handleTransition('Archive', 'archived')}
                    className="px-2.5 py-2 text-xs font-medium rounded border border-slate-300 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800"
                  >
                    Archive Record
                  </button>
                </div>
              </div>
            )}

            <div className="space-y-2 pt-2 border-t border-slate-200 dark:border-slate-800">
              <h4 className="text-xs font-semibold text-slate-600 dark:text-slate-300">Decision History</h4>
              {approvals.length === 0 ? (
                <p className="text-xs text-slate-500">No formal workflow decisions recorded yet.</p>
              ) : (
                approvals.map((a) => (
                  <div key={a.id} className="text-xs p-2.5 rounded border border-slate-200 dark:border-slate-700">
                    <div className="font-medium text-[#170F42] dark:text-[#F4F1E8]">
                      {a.fromStatus} → {a.toStatus}
                    </div>
                    <div className="text-[11px] text-slate-500 dark:text-slate-400 tabular-nums">
                      {a.actorName} · {a.decision.replace('_', ' ')} · {new Date(a.createdAt).toLocaleString()}
                    </div>
                    {a.note && <p className="mt-1 text-slate-600 dark:text-slate-300">{a.note}</p>}
                  </div>
                ))
              )}
            </div>
          </div>
        )}

        {tab === 'audit' && (
          <div className="space-y-2">
            <p className="text-[11px] text-slate-500 dark:text-slate-400">
              Immutable append-only log. Edits and deletions are prohibited by Firestore security rules.
            </p>
            {audit.length === 0 ? (
              <p className="text-xs text-slate-500">No audit events recorded yet.</p>
            ) : (
              audit.map((ev) => (
                <div key={ev.id} className="p-2.5 rounded border border-slate-200 dark:border-slate-800 text-xs">
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-mono text-[11px] text-[#0B8CD0] dark:text-[#05E1F7]">{ev.action}</span>
                    <span className="text-[10px] text-slate-400 tabular-nums">{new Date(ev.createdAt).toLocaleTimeString()}</span>
                  </div>
                  <p className="mt-1 text-slate-700 dark:text-slate-200">{ev.detail}</p>
                  <p className="mt-0.5 text-[11px] text-slate-500">{ev.actorName}</p>
                </div>
              ))
            )}
          </div>
        )}
      </div>
    </aside>
  );
}
