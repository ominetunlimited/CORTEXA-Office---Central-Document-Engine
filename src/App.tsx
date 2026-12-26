import React, { useEffect, useState } from 'react';
import { onAuthStateChanged, User } from 'firebase/auth';
import {
  Archive,
  BarChart3,
  Briefcase,
  CalendarDays,
  CheckSquare,
  ClipboardList,
  FileSpreadsheet,
  FileText,
  FileType2,
  FolderKanban,
  Globe2,
  LayoutDashboard,
  LogOut,
  Mail,
  Menu,
  Moon,
  Plug2,
  ScanText,
  ShieldCheck,
  Sun,
  Wallet,
  X,
} from 'lucide-react';
import { auth, signInWithGoogle, signOutFirebase, testFirestoreConnection } from './lib/firebase';
import {
  CorrespondenceItem,
  DocumentKind,
  ModuleLink,
  NavSection,
  OfficeDocument,
  OfficeTemplate,
  Organisation,
  SessionActor,
} from './types/office';
import {
  bootstrapOrganisation,
  flushSyncQueue,
  getPendingDraftCount,
  getPendingSyncCount,
  listCorrespondence,
  listDocuments,
} from './services/documentService';
import { DocumentEngine } from './services/documentEngine';
import { canAccessDocument, mapHostIdentityToActor } from './services/authBridge';
import { CortexaMark, ErrorBoundary } from './components/shared/BrandAndError';
import { OfflineSyncBadge, PWAInstallButton } from './components/shared/PwaControls';
import { ScanPrintCenter } from './components/scan/ScanPrintCenter';
import { CortexaWord } from './components/word/CortexaWord';
import { CortexaSheet } from './components/sheet/CortexaSheet';
import { CortexaPdf } from './components/pdf/CortexaPdf';
import { IntegrationHub } from './components/integrations/IntegrationHub';
import {
  ApprovalsQueueView,
  ArchiveView,
  ConnectView,
  CorrespondenceView,
  CreateContextOptions,
  ExecutiveDeskView,
  FinanceView,
  GovernanceView,
  MeetingsView,
  ReportsView,
  SecretaryDeskView,
  TemplatesGallery,
  WorkspaceOverview,
} from './components/modules/InstitutionalModules';

interface NavGroup {
  label: string;
  items: { key: NavSection; label: string; icon: React.ComponentType<{ className?: string }> }[];
}

const NAV_GROUPS: NavGroup[] = [
  {
    label: 'Institutional Desks',
    items: [
      { key: 'overview', label: 'Overview', icon: LayoutDashboard },
      { key: 'executive', label: 'Executive Desk', icon: Briefcase },
      { key: 'secretary', label: 'Secretary Desk', icon: ClipboardList },
      { key: 'correspondence', label: 'Correspondence', icon: Mail },
      { key: 'meetings', label: 'Meetings', icon: CalendarDays },
      { key: 'finance', label: 'Finance', icon: Wallet },
      { key: 'reports', label: 'Reports', icon: BarChart3 },
    ],
  },
  {
    label: 'Central Document Engine',
    items: [
      { key: 'word', label: 'CORTEXA Word', icon: FileText },
      { key: 'sheet', label: 'CORTEXA Sheet', icon: FileSpreadsheet },
      { key: 'pdf', label: 'CORTEXA PDF', icon: FileType2 },
      { key: 'scan', label: 'Scan & Print', icon: ScanText },
      { key: 'templates', label: 'Templates', icon: FolderKanban },
    ],
  },
  {
    label: 'Records & Governance',
    items: [
      { key: 'approvals', label: 'Approvals', icon: CheckSquare },
      { key: 'archive', label: 'Archive', icon: Archive },
      { key: 'connect', label: 'CORTEXA Connect', icon: Globe2 },
      { key: 'integrations', label: 'Integration Hub', icon: Plug2 },
      { key: 'governance', label: 'Security & Engines', icon: ShieldCheck },
    ],
  },
];

const FLAT_NAV = NAV_GROUPS.flatMap((g) => g.items);

function CortexaApp() {
  const [dark, setDark] = useState(false);
  const [authReady, setAuthReady] = useState(false);
  const [fbUser, setFbUser] = useState<User | null>(null);
  const [actor, setActor] = useState<SessionActor | null>(null);
  const [org, setOrg] = useState<Organisation | null>(null);
  const [documents, setDocuments] = useState<OfficeDocument[]>([]);
  const [correspondence, setCorrespondence] = useState<CorrespondenceItem[]>([]);
  const [section, setSection] = useState<NavSection>('overview');
  const [activeDocId, setActiveDocId] = useState<string | null>(null);
  const [mobileMenu, setMobileMenu] = useState(false);
  const [loadingWorkspace, setLoadingWorkspace] = useState(false);
  const [toast, setToast] = useState<string | null>(null);
  const [pendingSyncCount, setPendingSyncCount] = useState(0);
  const [syncingQueue, setSyncingQueue] = useState(false);

  const showToast = (msg: string) => {
    setToast(msg);
    setTimeout(() => setToast((cur) => (cur === msg ? null : cur)), 4200);
  };

  useEffect(() => {
    document.documentElement.classList.toggle('dark', dark);
  }, [dark]);

  useEffect(() => {
    void testFirestoreConnection();
    const unsub = onAuthStateChanged(auth, (u) => {
      setFbUser(u);
      setAuthReady(true);
      if (u) {
        setActor(
          mapHostIdentityToActor({
            uid: u.uid,
            displayName: u.displayName || u.email?.split('@')[0] || 'Authenticated Officer',
            email: u.email || '',
            mode: 'firebase',
          }),
        );
      } else {
        setActor((prev) => {
          if (prev?.mode === 'firebase') {
            setOrg(null);
            setDocuments([]);
            setCorrespondence([]);
            setActiveDocId(null);
            setSection('overview');
            return null;
          }
          return prev;
        });
      }
    });
    return unsub;
  }, []);

  const loadWorkspace = async (currentActor: SessionActor) => {
    setLoadingWorkspace(true);
    try {
      const { org: activeOrg, resolvedRole, resolvedDepartment } = await bootstrapOrganisation(currentActor);
      setOrg(activeOrg);
      if (resolvedRole !== currentActor.role || resolvedDepartment !== currentActor.department) {
        setActor((prev) =>
          prev && prev.uid === currentActor.uid
            ? { ...prev, role: resolvedRole, department: resolvedDepartment }
            : prev,
        );
      }
      const [docs, corr] = await Promise.all([
        listDocuments(currentActor, activeOrg.id),
        listCorrespondence(currentActor, activeOrg.id),
      ]);
      setDocuments(docs);
      setCorrespondence(corr);
    } catch (e) {
      const message = e instanceof Error ? e.message : 'Unable to load organisational workspace.';
      showToast(`Access denied or workspace error: ${message}`);
      setOrg(null);
      setDocuments([]);
      setCorrespondence([]);
      setActiveDocId(null);
    } finally {
      setLoadingWorkspace(false);
    }
  };

  const refreshSyncCount = async () => {
    setPendingSyncCount(await getPendingSyncCount());
  };

  const handleManualSync = async () => {
    if (!actor || syncingQueue) return;
    setSyncingQueue(true);
    try {
      const res = await flushSyncQueue(actor);
      await refreshSyncCount();
      if (res.synced > 0) {
        showToast(`Synced ${res.synced} offline change(s) to cloud.`);
        void loadWorkspace(actor);
      } else if (res.failed > 0) {
        showToast(`${res.failed} queued item(s) still waiting to sync.`);
      }
    } finally {
      setSyncingQueue(false);
    }
  };

  useEffect(() => {
    if (actor) {
      void loadWorkspace(actor);
      void refreshSyncCount();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [actor?.uid, actor?.mode]);

  useEffect(() => {
    const onQueueChange = () => void refreshSyncCount();
    const onBackOnline = () => {
      if (actor?.mode === 'firebase') void handleManualSync();
    };
    window.addEventListener('cortexa-sync-queue-changed', onQueueChange);
    window.addEventListener('online', onBackOnline);
    return () => {
      window.removeEventListener('cortexa-sync-queue-changed', onQueueChange);
      window.removeEventListener('online', onBackOnline);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [actor]);

  const enterLocalSandbox = () => {
    setActor(
      mapHostIdentityToActor({
        uid: 'local-officer',
        displayName: 'Ominet Officer',
        email: 'local@sandbox.invalid',
        mode: 'local',
        role: 'admin',
        department: 'Executive Office',
      }),
    );
  };

  const handleSignIn = async () => {
    try {
      await signInWithGoogle();
    } catch (e) {
      showToast(`Sign-in cancelled or failed: ${e instanceof Error ? e.message : 'Error'}`);
    }
  };

  const handleSignOut = async () => {
    if (actor?.mode === 'firebase') await signOutFirebase();
    setActor(null);
    setOrg(null);
    setDocuments([]);
    setCorrespondence([]);
    setActiveDocId(null);
    setSection('overview');
  };

  const openDocument = (doc: OfficeDocument) => {
    setActiveDocId(doc.id);
    setSection(doc.kind);
    setMobileMenu(false);
  };

  const handleCreateFromContext = async (opts: CreateContextOptions): Promise<OfficeDocument | null> => {
    if (!actor || !org) return null;
    try {
      const created = await DocumentEngine.createFromContext(actor, org, opts);
      setDocuments((prev) => [created, ...prev]);
      openDocument(created);
      showToast(`Created ${created.referenceNumber} via Central Document Engine.`);
      return created;
    } catch (e) {
      showToast(e instanceof Error ? e.message : 'Document creation failed.');
      return null;
    }
  };

  const handleCreateBlank = async (kind: DocumentKind) => {
    await handleCreateFromContext({
      kind,
      title: kind === 'word' ? 'Untitled Word Document' : kind === 'sheet' ? 'Untitled Workbook' : 'Untitled PDF Workspace',
      moduleLink: kind === 'sheet' ? 'Finance' : 'Documents',
      templateId: kind === 'word' ? 'tpl-official-letter' : undefined,
    });
  };

  const handleUseTemplate = async (tpl: OfficeTemplate) => {
    await handleCreateFromContext({
      kind: tpl.kind,
      title: tpl.title,
      department: tpl.department,
      moduleLink: tpl.moduleLink,
      templateId: tpl.id,
      summary: tpl.description,
    });
  };

  const handleImportExternalFile = async (file: File, moduleLink: ModuleLink = 'Documents') => {
    if (!actor || !org) return;
    try {
      const { doc: created, warnings } = await DocumentEngine.importFile(actor, org, file, moduleLink);
      setDocuments((prev) => [created, ...prev]);
      openDocument(created);
      showToast(
        warnings.length
          ? `Imported ${file.name} (${warnings.length} compatibility note${warnings.length > 1 ? 's' : ''}).`
          : `Imported ${file.name} into ${created.kind.toUpperCase()} engine.`,
      );
    } catch (e) {
      showToast(e instanceof Error ? e.message : 'External import failed.');
    }
  };

  // Unauthenticated Institutional Welcome Gate
  if (!authReady) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-[#F4F1E8] dark:bg-[#0B081F]">
        <p className="text-sm text-[#170F42] dark:text-[#F4F1E8]">Initializing CORTEXA Office...</p>
      </div>
    );
  }

  if (!actor) {
    return (
      <div className="min-h-screen bg-[#F4F1E8] dark:bg-[#0B081F] flex flex-col">
        <header className="flex items-center justify-between px-8 py-5 border-b border-slate-300/60 dark:border-slate-800">
          <div className="flex items-center gap-2.5">
            <CortexaMark className="w-8 h-8" />
            <span className="text-base font-bold tracking-tight text-[#170F42] dark:text-[#F4F1E8] whitespace-nowrap">CORTEXA Office</span>
          </div>
          <button
            onClick={() => setDark((d) => !d)}
            className="p-2 rounded-md border border-slate-300 dark:border-slate-700 text-[#170F42] dark:text-[#F4F1E8]"
            aria-label="Toggle color theme"
          >
            {dark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
          </button>
        </header>

        <main className="flex-1 flex items-center justify-center px-6 py-12">
          <div className="max-w-4xl w-full grid grid-cols-1 lg:grid-cols-12 gap-8 items-stretch">
            <div className="lg:col-span-7 flex flex-col justify-center space-y-5">
              <p className="text-xs font-medium text-[#0B8CD0] dark:text-[#05E1F7]">
                Ominet Digital · Central Document Engine Platform
              </p>
              <h1 className="text-3xl md:text-4xl font-bold tracking-tight text-[#170F42] dark:text-[#F4F1E8] text-balance leading-tight">
                One Document Engine across every institutional workflow
              </h1>
              <p className="text-sm text-slate-600 dark:text-slate-300 leading-relaxed max-w-xl">
                Draft official correspondence, manage budgets and procurement workbooks, run verified destructive PDF redaction, and exchange DOCX, ODT, RTF, XLSX, ODS, CSV, and PDF records under a single permissioned lifecycle.
              </p>
              <div className="grid grid-cols-3 gap-4 pt-3 border-t border-slate-300/70 dark:border-slate-800 text-xs">
                <div>
                  <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">CORTEXA Word</div>
                  <div className="text-slate-500 mt-0.5">DOCX, ODT, RTF, Mail Merge</div>
                </div>
                <div>
                  <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">CORTEXA Sheet</div>
                  <div className="text-slate-500 mt-0.5">55+ Formulas, Charts, Pivots</div>
                </div>
                <div>
                  <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">CORTEXA PDF</div>
                  <div className="text-slate-500 mt-0.5">Merge, OCR, True Redaction</div>
                </div>
              </div>
            </div>

            <div className="lg:col-span-5 bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-xl p-7 flex flex-col justify-between space-y-6">
              <div className="space-y-2">
                <h2 className="text-lg font-bold text-[#170F42] dark:text-[#F4F1E8]">Access Workspace</h2>
                <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">
                  Sign in with Google for persistent tenant-isolated Firestore records, role-based access rules, and audit logs.
                </p>
              </div>
              <div className="space-y-3">
                <button
                  onClick={handleSignIn}
                  className="w-full py-2.5 px-4 text-sm font-semibold rounded-md bg-[#170F42] text-[#F4F1E8] hover:opacity-90 transition-opacity"
                >
                  Sign in with Google
                </button>
                <button
                  onClick={enterLocalSandbox}
                  className="w-full py-2.5 px-4 text-xs font-semibold rounded-md border border-slate-300 dark:border-slate-700 text-[#170F42] dark:text-[#F4F1E8] hover:bg-slate-50 dark:hover:bg-slate-800"
                >
                  Open Local Sandbox (Browser Storage Only)
                </button>
              </div>
              <p className="text-[11px] text-slate-500 leading-relaxed">
                Local Sandbox lets you evaluate every Word, Sheet, and PDF capability immediately without creating cloud records. Real multi-user persistence requires Google Sign-In.
                {fbUser ? ` Signed in as ${fbUser.email}` : ''}
              </p>
            </div>
          </div>
        </main>
      </div>
    );
  }

  const activeDoc =
    documents.find(
      (d) =>
        d.id === activeDocId &&
        (section === d.kind || section === 'overview') &&
        canAccessDocument(actor, org?.id ?? null, d),
    ) ||
    documents.find(
      (d) =>
        d.kind === (section === 'word' || section === 'sheet' || section === 'pdf' ? section : 'word') &&
        canAccessDocument(actor, org?.id ?? null, d),
    ) ||
    null;

  const isEditorSection = section === 'word' || section === 'sheet' || section === 'pdf';
  const sectionLabel = FLAT_NAV.find((n) => n.key === section)?.label || 'Overview';

  const handleDocUpdated = (next: OfficeDocument) => {
    setDocuments((prev) => prev.map((d) => (d.id === next.id ? next : d)));
  };

  const handleDocCreated = (created: OfficeDocument, openNow?: boolean) => {
    setDocuments((prev) => [created, ...prev]);
    if (openNow) openDocument(created);
  };

  return (
    <div className="h-screen w-screen flex overflow-hidden bg-[#F4F1E8] dark:bg-[#0B081F]">
      {/* Sidebar */}
      <aside
        className={`no-print fixed lg:static inset-y-0 left-0 z-40 w-60 shrink-0 bg-[#170F42] text-[#F4F1E8] flex flex-col transition-transform ${
          mobileMenu ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'
        }`}
      >
        <div className="h-14 px-5 flex items-center justify-between border-b border-white/10">
          <div className="flex items-center gap-2.5">
            <CortexaMark className="w-7 h-7" />
            <span className="text-sm font-bold tracking-tight whitespace-nowrap">CORTEXA Office</span>
          </div>
          <button onClick={() => setMobileMenu(false)} className="lg:hidden p-1 text-white/70">
            <X className="w-4 h-4" />
          </button>
        </div>

        <nav className="flex-1 overflow-y-auto px-3 py-3 space-y-4">
          {NAV_GROUPS.map((group) => (
            <div key={group.label} className="space-y-0.5">
              <div className="px-3 pb-1 text-[10px] font-semibold uppercase tracking-wider text-[#F4F1E8]/45">
                {group.label}
              </div>
              {group.items.map(({ key, label, icon: Icon }) => {
                const active = section === key;
                return (
                  <button
                    key={key}
                    onClick={() => {
                      setSection(key);
                      setMobileMenu(false);
                    }}
                    className={`w-full flex items-center gap-2.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                      active
                        ? 'bg-[#0B8CD0] text-white'
                        : 'text-[#F4F1E8]/80 hover:bg-white/10 hover:text-white'
                    }`}
                  >
                    <Icon className="w-3.5 h-3.5 shrink-0" />
                    <span>{label}</span>
                  </button>
                );
              })}
            </div>
          ))}
        </nav>

        <div className="p-4 border-t border-white/10 text-xs space-y-2">
          <div className="truncate font-semibold text-white">{actor.displayName}</div>
          <div className="text-[11px] text-[#F4F1E8]/60 truncate">
            {actor.role} · {actor.department}
          </div>
          <div className="text-[10px] text-[#F4F1E8]/45 truncate">
            {actor.mode === 'firebase' ? 'Single Sign-On (Firestore)' : 'Local Browser Sandbox'} · {org?.code || 'OMN'}
          </div>
          <button
            onClick={handleSignOut}
            className="w-full flex items-center justify-center gap-1.5 py-1.5 text-[11px] font-medium rounded bg-white/10 hover:bg-white/20 text-white"
          >
            <LogOut className="w-3.5 h-3.5" /> {actor.mode === 'firebase' ? 'Sign Out' : 'Exit Sandbox'}
          </button>
        </div>
      </aside>

      {/* Main Column */}
      <div className="flex-1 flex flex-col min-w-0 h-full overflow-hidden">
        {actor.mode === 'local' && (
          <div className="no-print px-4 py-1.5 bg-amber-100 dark:bg-amber-950/60 border-b border-amber-300 dark:border-amber-800 text-[11px] font-medium text-amber-950 dark:text-amber-200 flex flex-wrap items-center justify-between gap-2">
            <span>
              Local Browser Sandbox — Data is stored only in this browser. Sign in with Google for tenant-isolated Firestore persistence.
            </span>
            <button onClick={handleSignIn} className="underline font-semibold whitespace-nowrap">
              Sign in with Google
            </button>
          </div>
        )}

        <header className="no-print h-14 shrink-0 px-4 md:px-6 bg-white dark:bg-[#120C34] border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <button onClick={() => setMobileMenu(true)} className="lg:hidden p-1.5 rounded border border-slate-300 dark:border-slate-700">
              <Menu className="w-4 h-4" />
            </button>
            <span className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8] truncate whitespace-nowrap">
              {sectionLabel}
            </span>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {isEditorSection && (
              <select
                aria-label="Switch open document"
                value={activeDoc?.id || ''}
                onChange={(e) => setActiveDocId(e.target.value)}
                className="hidden sm:block max-w-[240px] text-xs px-2.5 py-1.5 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] text-[#170F42] dark:text-[#F4F1E8]"
              >
                {documents
                  .filter((d) => d.kind === section)
                  .map((d) => (
                    <option key={d.id} value={d.id}>
                      {d.title}
                    </option>
                  ))}
              </select>
            )}
            <OfflineSyncBadge
              pendingCount={pendingSyncCount}
              syncing={syncingQueue}
              onSyncNow={() => void handleManualSync()}
            />
            <PWAInstallButton />
            <button
              onClick={() => setDark((d) => !d)}
              className="p-2 rounded-md border border-slate-200 dark:border-slate-700 text-[#170F42] dark:text-[#F4F1E8] hover:bg-slate-50 dark:hover:bg-slate-800"
              aria-label="Toggle theme"
            >
              {dark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
            </button>
          </div>
        </header>

        <main className="flex-1 overflow-y-auto min-h-0">
          {loadingWorkspace || !org ? (
            <div className="p-10 text-sm text-slate-500">Loading institutional workspace...</div>
          ) : section === 'overview' ? (
            <WorkspaceOverview
              org={org}
              documents={documents}
              correspondence={correspondence}
              pendingDrafts={getPendingDraftCount()}
              onOpenDoc={openDocument}
              onCreateBlank={handleCreateBlank}
              onImportFile={handleImportExternalFile}
              onNavigate={(sec) => setSection(sec)}
            />
          ) : section === 'executive' ? (
            <ExecutiveDeskView
              actor={actor}
              documents={documents}
              onOpenDoc={openDocument}
              onDocUpdated={handleDocUpdated}
              onCreateFromContext={handleCreateFromContext}
              onToast={showToast}
            />
          ) : section === 'secretary' ? (
            <SecretaryDeskView
              documents={documents}
              correspondence={correspondence}
              onOpenDoc={openDocument}
              onCreateFromContext={handleCreateFromContext}
              onNavigate={(sec) => setSection(sec)}
            />
          ) : section === 'meetings' ? (
            <MeetingsView
              documents={documents}
              onOpenDoc={openDocument}
              onCreateFromContext={handleCreateFromContext}
            />
          ) : section === 'finance' ? (
            <FinanceView
              actor={actor}
              org={org}
              documents={documents}
              onOpenDoc={openDocument}
              onCreateFromContext={handleCreateFromContext}
              onDocCreated={handleDocCreated}
              onToast={showToast}
            />
          ) : section === 'reports' ? (
            <ReportsView
              actor={actor}
              org={org}
              documents={documents}
              onOpenDoc={openDocument}
              onCreateFromContext={handleCreateFromContext}
              onDocCreated={handleDocCreated}
              onToast={showToast}
            />
          ) : section === 'connect' ? (
            <ConnectView
              org={org}
              documents={documents}
              onOpenDoc={openDocument}
              onImportFile={handleImportExternalFile}
              onNavigate={(sec) => setSection(sec)}
            />
          ) : section === 'word' ? (
            activeDoc && activeDoc.kind === 'word' ? (
              <CortexaWord
                actor={actor}
                org={org}
                doc={activeDoc}
                onDocUpdated={handleDocUpdated}
                onDocCreated={handleDocCreated}
                onToast={showToast}
              />
            ) : (
              <EmptyEditorState kind="word" onCreate={() => handleCreateBlank('word')} />
            )
          ) : section === 'sheet' ? (
            activeDoc && activeDoc.kind === 'sheet' ? (
              <CortexaSheet
                actor={actor}
                org={org}
                doc={activeDoc}
                onDocUpdated={handleDocUpdated}
                onDocCreated={handleDocCreated}
                onToast={showToast}
              />
            ) : (
              <EmptyEditorState kind="sheet" onCreate={() => handleCreateBlank('sheet')} />
            )
          ) : section === 'pdf' ? (
            activeDoc && activeDoc.kind === 'pdf' ? (
              <CortexaPdf
                actor={actor}
                org={org}
                doc={activeDoc}
                onDocUpdated={handleDocUpdated}
                onDocCreated={handleDocCreated}
                onToast={showToast}
              />
            ) : (
              <EmptyEditorState kind="pdf" onCreate={() => handleCreateBlank('pdf')} />
            )
          ) : section === 'scan' ? (
            <ScanPrintCenter
              actor={actor}
              org={org}
              documents={documents}
              onDocCreated={handleDocCreated}
              onRefreshCorrespondence={() => void loadWorkspace(actor)}
              onToast={showToast}
            />
          ) : section === 'correspondence' ? (
            <CorrespondenceView
              actor={actor}
              org={org}
              items={correspondence}
              documents={documents}
              onRefresh={() => void loadWorkspace(actor)}
              onOpenDoc={openDocument}
              onCreateFromContext={handleCreateFromContext}
              onDocCreated={handleDocCreated}
              onToast={showToast}
            />
          ) : section === 'approvals' ? (
            <ApprovalsQueueView
              actor={actor}
              documents={documents}
              onOpenDoc={openDocument}
              onDocUpdated={handleDocUpdated}
              onToast={showToast}
            />
          ) : section === 'archive' ? (
            <ArchiveView
              actor={actor}
              orgId={org.id}
              documents={documents}
              onOpenDoc={openDocument}
              onImportFile={handleImportExternalFile}
              onDeleted={(id) => setDocuments((prev) => prev.filter((d) => d.id !== id))}
              onToast={showToast}
            />
          ) : section === 'templates' ? (
            <TemplatesGallery onUseTemplate={handleUseTemplate} />
          ) : section === 'integrations' ? (
            <IntegrationHub
              actor={actor}
              org={org}
              onOrgUpdated={setOrg}
              onImportExternalFile={(f) => handleImportExternalFile(f, 'CORTEXA Connect')}
              onToast={showToast}
            />
          ) : (
            <GovernanceView actor={actor} org={org} />
          )}
        </main>
      </div>

      {toast && (
        <div
          role="status"
          className="no-print fixed bottom-5 right-5 z-50 max-w-sm px-4 py-2.5 rounded-md bg-[#170F42] text-[#F4F1E8] text-xs font-medium shadow-lg border border-[#05E1F7]/40"
        >
          {toast}
        </div>
      )}
    </div>
  );
}

function EmptyEditorState({ kind, onCreate }: { kind: DocumentKind; onCreate: () => void }) {
  const label = kind === 'word' ? 'CORTEXA Word Document' : kind === 'sheet' ? 'CORTEXA Sheet Workbook' : 'CORTEXA PDF Workspace';
  return (
    <div className="h-full flex items-center justify-center p-8">
      <div className="text-center max-w-md space-y-3">
        <h2 className="text-lg font-semibold text-[#170F42] dark:text-[#F4F1E8]">No active {label}</h2>
        <p className="text-xs text-slate-600 dark:text-slate-300">Create a new record linked to the Central Document Engine to begin editing.</p>
        <button onClick={onCreate} className="px-4 py-2 text-xs font-semibold rounded-md bg-[#0B8CD0] text-white">
          Create {label}
        </button>
      </div>
    </div>
  );
}

export default function App() {
  return (
    <ErrorBoundary>
      <CortexaApp />
    </ErrorBoundary>
  );
}
