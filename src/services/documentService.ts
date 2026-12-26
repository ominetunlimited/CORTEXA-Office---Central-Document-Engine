import {
  collection,
  doc,
  getDoc,
  getDocs,
  limit,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  Timestamp,
  updateDoc,
  where,
  deleteDoc,
} from 'firebase/firestore';
import { db, handleFirestoreError, OperationType } from '../lib/firebase';
import {
  CorrespondenceItem,
  DocumentApproval,
  DocumentAuditEvent,
  DocumentComment,
  DocumentKind,
  DocumentVersion,
  LifecycleStatus,
  MemberRole,
  ModuleLink,
  OfficeDocument,
  Organisation,
  SessionActor,
} from '../types/office';
import { OFFICE_TEMPLATES } from '../data/templates';
import {
  cacheCorrespondence,
  cacheDocuments,
  countSyncOps,
  enqueueSyncOp,
  getCachedCorrespondence,
  getCachedDocuments,
  listSyncOps,
  removeSyncOp,
  upsertCachedCorrespondence,
  upsertCachedDocument,
} from '../lib/offlineStore';

function isNetworkUnavailable(err: unknown): boolean {
  if (typeof navigator !== 'undefined' && !navigator.onLine) return true;
  const msg = err instanceof Error ? err.message.toLowerCase() : String(err).toLowerCase();
  return msg.includes('offline') || msg.includes('network') || msg.includes('unavailable') || msg.includes('failed to fetch');
}

const LOCAL_PREFIX = 'cortexa_office_v1_';

function newId(prefix: string): string {
  const rand = Math.random().toString(36).slice(2, 10);
  return `${prefix}-${Date.now().toString(36)}-${rand}`;
}

function toIso(val: unknown): string {
  if (!val) return new Date().toISOString();
  if (val instanceof Timestamp) return val.toDate().toISOString();
  if (typeof val === 'string') return val;
  if (typeof val === 'object' && val !== null && 'seconds' in val) {
    return new Date((val as { seconds: number }).seconds * 1000).toISOString();
  }
  return new Date().toISOString();
}

function loadLocal<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(LOCAL_PREFIX + key);
    return raw ? (JSON.parse(raw) as T) : fallback;
  } catch {
    return fallback;
  }
}

function saveLocal<T>(key: string, value: T): void {
  try {
    localStorage.setItem(LOCAL_PREFIX + key, JSON.stringify(value));
  } catch {
    // storage full or unavailable
  }
}

// Offline draft queue for interrupted saves
export interface OfflineDraft {
  docId: string;
  baseVersion: number;
  title: string;
  bodyContent: string;
  savedAt: string;
}

export function saveOfflineDraft(draft: OfflineDraft): void {
  const drafts = loadLocal<Record<string, OfflineDraft>>('offline_drafts', {});
  drafts[draft.docId] = draft;
  saveLocal('offline_drafts', drafts);
}

export function getOfflineDraft(docId: string): OfflineDraft | null {
  const drafts = loadLocal<Record<string, OfflineDraft>>('offline_drafts', {});
  return drafts[docId] || null;
}

export function clearOfflineDraft(docId: string): void {
  const drafts = loadLocal<Record<string, OfflineDraft>>('offline_drafts', {});
  delete drafts[docId];
  saveLocal('offline_drafts', drafts);
}

export function getPendingDraftCount(): number {
  const drafts = loadLocal<Record<string, OfflineDraft>>('offline_drafts', {});
  return Object.keys(drafts).length;
}

export async function getPendingSyncCount(): Promise<number> {
  const queued = await countSyncOps();
  return queued + getPendingDraftCount();
}

export async function flushSyncQueue(actor: SessionActor): Promise<{ synced: number; failed: number }> {
  if (actor.mode !== 'firebase' || (typeof navigator !== 'undefined' && !navigator.onLine)) {
    return { synced: 0, failed: 0 };
  }
  const ops = await listSyncOps();
  let synced = 0;
  let failed = 0;
  for (const op of ops) {
    try {
      if (op.type === 'create_doc') {
        const record = op.payload.record as OfficeDocument;
        await setDoc(doc(db, 'documents', record.id), {
          orgId: record.orgId,
          kind: record.kind,
          title: record.title,
          referenceNumber: record.referenceNumber,
          department: record.department,
          moduleLink: record.moduleLink,
          status: record.status,
          ownerId: record.ownerId,
          ownerName: record.ownerName,
          updatedBy: record.updatedBy,
          updatedByName: record.updatedByName,
          versionNumber: record.versionNumber,
          isArchived: record.isArchived,
          isLocked: record.isLocked,
          summary: record.summary || '',
          bodyContent: record.bodyContent,
          ...(record.linkedDocId ? { linkedDocId: record.linkedDocId } : {}),
          retentionYears: record.retentionYears,
          collaboratorIds: record.collaboratorIds,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      } else if (op.type === 'save_doc') {
        const docId = op.payload.docId as string;
        const patch = op.payload.patch as Record<string, unknown>;
        await updateDoc(doc(db, 'documents', docId), {
          ...patch,
          updatedBy: actor.uid,
          updatedByName: actor.displayName,
          updatedAt: serverTimestamp(),
        });
        clearOfflineDraft(docId);
      } else if (op.type === 'create_corr') {
        const record = op.payload.record as CorrespondenceItem;
        await setDoc(doc(db, 'correspondence', record.id), {
          orgId: record.orgId,
          direction: record.direction,
          referenceNumber: record.referenceNumber,
          subject: record.subject,
          counterparty: record.counterparty,
          department: record.department,
          status: record.status,
          ...(record.linkedDocId ? { linkedDocId: record.linkedDocId } : {}),
          ownerId: actor.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      } else if (op.type === 'link_corr') {
        const corrId = op.payload.corrId as string;
        await updateDoc(doc(db, 'correspondence', corrId), {
          linkedDocId: op.payload.linkedDocId,
          status: op.payload.status,
          updatedAt: serverTimestamp(),
        });
      }
      await removeSyncOp(op.opId);
      synced++;
    } catch {
      failed++;
    }
  }
  return { synced, failed };
}

export function makeDefaultOrg(actor: SessionActor): Organisation {
  return {
    id: `org-${actor.uid.slice(0, 12).replace(/[^a-zA-Z0-9_-]/g, '') || 'ominet'}`,
    name: 'Ominet Digital Institution',
    code: 'OMN',
    ownerId: actor.uid,
    letterheadLine1: 'OMINET DIGITAL INSTITUTION',
    letterheadLine2: 'Office of the Secretariat · Enterprise Governance & Operations',
    retentionYears: 7,
    externalSharingAllowed: false,
    aiAssistEnabled: false,
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
  };
}

function seedLocalWorkspace(actor: SessionActor, org: Organisation) {
  const existingDocs = loadLocal<OfficeDocument[]>('documents', []);
  if (existingDocs.length > 0) return;

  const now = new Date().toISOString();
  const letterTpl = OFFICE_TEMPLATES.find((t) => t.id === 'tpl-official-letter')!;
  const memoTpl = OFFICE_TEMPLATES.find((t) => t.id === 'tpl-internal-memo')!;
  const budgetTpl = OFFICE_TEMPLATES.find((t) => t.id === 'tpl-annual-budget')!;
  const riskTpl = OFFICE_TEMPLATES.find((t) => t.id === 'tpl-risk-register')!;

  const doc1: OfficeDocument = {
    id: 'doc-welcome-letter',
    orgId: org.id,
    kind: 'word',
    title: 'Annual Governance Coordination Notice',
    referenceNumber: 'OMN/ADM/2026/014',
    department: 'Administration & Secretariat',
    moduleLink: 'Correspondence',
    status: 'Internal Review',
    ownerId: actor.uid,
    ownerName: actor.displayName,
    updatedBy: actor.uid,
    updatedByName: actor.displayName,
    versionNumber: 2,
    isArchived: false,
    isLocked: false,
    summary: 'Formal notice circulating Q1 compliance dates and document workflow guidance.',
    bodyContent: letterTpl.bodyFactory(org, actor.displayName),
    retentionYears: 7,
    collaboratorIds: [actor.uid],
    createdAt: now,
    updatedAt: now,
  };

  const doc2: OfficeDocument = {
    id: 'doc-workflow-memo',
    orgId: org.id,
    kind: 'word',
    title: 'Unified Document Lifecycle Directive',
    referenceNumber: 'OMN/MEMO/2026/04',
    department: 'Executive Office',
    moduleLink: 'Executive Desk',
    status: 'Draft',
    ownerId: actor.uid,
    ownerName: actor.displayName,
    updatedBy: actor.uid,
    updatedByName: actor.displayName,
    versionNumber: 1,
    isArchived: false,
    isLocked: false,
    summary: 'Operational guidance for moving records through review, approval, and archive.',
    bodyContent: memoTpl.bodyFactory(org, actor.displayName),
    retentionYears: 7,
    collaboratorIds: [actor.uid],
    createdAt: now,
    updatedAt: now,
  };

  const doc3: OfficeDocument = {
    id: 'doc-annual-budget',
    orgId: org.id,
    kind: 'sheet',
    title: 'FY2027 Institutional Budget',
    referenceNumber: 'OMN/FIN/2027/01',
    department: 'Finance & Accounts',
    moduleLink: 'Finance',
    status: 'Approval',
    ownerId: actor.uid,
    ownerName: actor.displayName,
    updatedBy: actor.uid,
    updatedByName: actor.displayName,
    versionNumber: 1,
    isArchived: false,
    isLocked: false,
    summary: 'Departmental allocation, actual spend, variance formulas, and executive summary sheet.',
    bodyContent: budgetTpl.bodyFactory(org, actor.displayName),
    retentionYears: 10,
    collaboratorIds: [actor.uid],
    createdAt: now,
    updatedAt: now,
  };

  const doc4: OfficeDocument = {
    id: 'doc-risk-register',
    orgId: org.id,
    kind: 'sheet',
    title: 'Enterprise Risk Register',
    referenceNumber: 'OMN/AUD/2026/09',
    department: 'Audit & Risk',
    moduleLink: 'Reports',
    status: 'Draft',
    ownerId: actor.uid,
    ownerName: actor.displayName,
    updatedBy: actor.uid,
    updatedByName: actor.displayName,
    versionNumber: 1,
    isArchived: false,
    isLocked: false,
    summary: 'Likelihood × Impact scoring model with automated ratings and validation rules.',
    bodyContent: riskTpl.bodyFactory(org, actor.displayName),
    retentionYears: 7,
    collaboratorIds: [actor.uid],
    createdAt: now,
    updatedAt: now,
  };

  saveLocal('documents', [doc1, doc2, doc3, doc4]);

  saveLocal('correspondence', [
    {
      id: 'corr-001',
      orgId: org.id,
      direction: 'outgoing',
      referenceNumber: 'OMN/ADM/2026/014',
      subject: 'Annual Governance Coordination Notice',
      counterparty: 'National Compliance Secretariat',
      department: 'Administration & Secretariat',
      status: 'In Review',
      linkedDocId: doc1.id,
      ownerId: actor.uid,
      createdAt: now,
      updatedAt: now,
    },
    {
      id: 'corr-002',
      orgId: org.id,
      direction: 'incoming',
      referenceNumber: 'EXT/MIN/2026/882',
      subject: 'Request for Audited FY2027 Budget Schedules',
      counterparty: 'Ministry of Finance & Planning',
      department: 'Finance & Accounts',
      status: 'Draft Reply',
      linkedDocId: doc3.id,
      ownerId: actor.uid,
      createdAt: now,
      updatedAt: now,
    },
  ] as CorrespondenceItem[]);

  saveLocal(`comments_${doc1.id}`, [
    {
      id: 'cmt-1',
      orgId: org.id,
      authorId: actor.uid,
      authorName: actor.displayName,
      text: 'Confirm the 22 January submission deadline with Finance before finalising.',
      anchorRef: 'Section: Deliverables Table',
      visibility: 'internal',
      kind: 'comment',
      resolved: false,
      createdAt: now,
    },
  ] as DocumentComment[]);

  saveLocal(`versions_${doc1.id}`, [
    {
      id: 'ver-1',
      orgId: org.id,
      versionNumber: 1,
      label: 'Initial Draft',
      authorId: actor.uid,
      authorName: actor.displayName,
      bodyContent: doc1.bodyContent.replace('fourteen (14) working days', 'ten (10) working days'),
      summary: 'Initial draft prior to legal review extension.',
      createdAt: now,
    },
    {
      id: 'ver-2',
      orgId: org.id,
      versionNumber: 2,
      label: 'Extended Response Window',
      authorId: actor.uid,
      authorName: actor.displayName,
      bodyContent: doc1.bodyContent,
      summary: 'Updated response deadline from 10 to 14 working days.',
      createdAt: now,
    },
  ] as DocumentVersion[]);

  saveLocal(`audit_${doc1.id}`, [
    {
      id: 'aud-1',
      orgId: org.id,
      actorId: actor.uid,
      actorName: actor.displayName,
      action: 'document.created',
      detail: 'Created from template Official Institutional Letter.',
      createdAt: now,
    },
    {
      id: 'aud-2',
      orgId: org.id,
      actorId: actor.uid,
      actorName: actor.displayName,
      action: 'workflow.submitted',
      detail: 'Submitted from Draft to Internal Review.',
      createdAt: now,
    },
  ] as DocumentAuditEvent[]);
}

export interface BootstrapResult {
  org: Organisation;
  resolvedRole: MemberRole;
  resolvedDepartment: string;
}

export async function bootstrapOrganisation(actor: SessionActor): Promise<BootstrapResult> {
  if (actor.mode === 'local') {
    const existing = loadLocal<Organisation | null>('org', null);
    const org = existing || makeDefaultOrg(actor);
    saveLocal('org', org);
    seedLocalWorkspace(actor, org);
    return {
      org,
      resolvedRole: actor.role,
      resolvedDepartment: actor.department,
    };
  }

  // Firebase mode: REUSE existing user & org membership records — never overwrite existing role or create duplicate orgs.
  const userRef = doc(db, 'users', actor.uid);
  try {
    const userSnap = await getDoc(userRef);
    const existingOrgId = userSnap.exists() ? (userSnap.data().activeOrgId as string | undefined) : undefined;
    const defaultOrg = makeDefaultOrg(actor);
    const orgId = existingOrgId || defaultOrg.id;

    const orgRef = doc(db, 'organisations', orgId);
    const orgSnap = await getDoc(orgRef);

    const memberRef = doc(db, 'organisations', orgId, 'members', actor.uid);
    let resolvedRole: MemberRole = actor.role;
    let resolvedDepartment = actor.department;

    if (!orgSnap.exists()) {
      // Brand-new tenant bootstrap only when no existing organisation exists for this authenticated UID.
      await setDoc(orgRef, {
        name: defaultOrg.name,
        code: defaultOrg.code,
        ownerId: actor.uid,
        letterheadLine1: defaultOrg.letterheadLine1,
        letterheadLine2: defaultOrg.letterheadLine2,
        retentionYears: defaultOrg.retentionYears,
        externalSharingAllowed: defaultOrg.externalSharingAllowed,
        aiAssistEnabled: defaultOrg.aiAssistEnabled,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      resolvedRole = 'admin';
      resolvedDepartment = 'Executive Office';
      await setDoc(memberRef, {
        userId: actor.uid,
        displayName: actor.displayName,
        role: resolvedRole,
        department: resolvedDepartment,
        active: true,
        joinedAt: serverTimestamp(),
      });
    } else {
      // Reuse existing membership & enforce deactivation.
      const memberSnap = await getDoc(memberRef);
      if (memberSnap.exists()) {
        const m = memberSnap.data();
        if (m.active === false) {
          throw new Error('Your organisation membership is deactivated. Contact your CORTEXA administrator.');
        }
        resolvedRole = (m.role as MemberRole) || 'staff';
        resolvedDepartment = (m.department as string) || actor.department;
      } else if (orgSnap.data().ownerId === actor.uid) {
        resolvedRole = 'admin';
        resolvedDepartment = 'Executive Office';
        await setDoc(memberRef, {
          userId: actor.uid,
          displayName: actor.displayName,
          role: resolvedRole,
          department: resolvedDepartment,
          active: true,
          joinedAt: serverTimestamp(),
        });
      } else {
        throw new Error('No active organisation membership found for this account.');
      }
    }

    if (!userSnap.exists()) {
      await setDoc(
        userRef,
        {
          displayName: actor.displayName,
          activeOrgId: orgId,
          department: resolvedDepartment,
          updatedAt: serverTimestamp(),
        },
        { merge: true },
      );
    }

    if (actor.email) {
      const privateRef = doc(db, 'users', actor.uid, 'private', 'profile');
      const privateSnap = await getDoc(privateRef);
      if (!privateSnap.exists()) {
        await setDoc(
          privateRef,
          {
            email: actor.email,
            updatedAt: serverTimestamp(),
          },
          { merge: true },
        );
      }
    }

    const refreshed = await getDoc(orgRef);
    const data = refreshed.data()!;
    return {
      org: {
        id: orgId,
        name: data.name,
        code: data.code,
        ownerId: data.ownerId,
        letterheadLine1: data.letterheadLine1,
        letterheadLine2: data.letterheadLine2,
        retentionYears: data.retentionYears,
        externalSharingAllowed: data.externalSharingAllowed,
        aiAssistEnabled: data.aiAssistEnabled,
        createdAt: toIso(data.createdAt),
        updatedAt: toIso(data.updatedAt),
      },
      resolvedRole,
      resolvedDepartment,
    };
  } catch (err) {
    handleFirestoreError(err, OperationType.WRITE, 'organisations/bootstrap');
  }
}

export async function updateOrganisationPolicy(
  actor: SessionActor,
  org: Organisation,
  patch: Partial<Pick<Organisation, 'name' | 'letterheadLine1' | 'letterheadLine2' | 'retentionYears' | 'externalSharingAllowed' | 'aiAssistEnabled'>>,
): Promise<Organisation> {
  const updated: Organisation = { ...org, ...patch, updatedAt: new Date().toISOString() };
  if (actor.mode === 'local') {
    saveLocal('org', updated);
    return updated;
  }
  const ref = doc(db, 'organisations', org.id);
  try {
    await updateDoc(ref, { ...patch, updatedAt: serverTimestamp() });
    return updated;
  } catch (err) {
    handleFirestoreError(err, OperationType.UPDATE, `organisations/${org.id}`);
  }
}

export async function listDocuments(actor: SessionActor, orgId: string): Promise<OfficeDocument[]> {
  if (actor.mode === 'local') {
    const docs = loadLocal<OfficeDocument[]>('documents', [])
      .filter((d) => d.orgId === orgId)
      .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
    void cacheDocuments(docs);
    return docs;
  }
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return getCachedDocuments(orgId);
  }
  try {
    const q = query(
      collection(db, 'documents'),
      where('collaboratorIds', 'array-contains', actor.uid),
      limit(100),
    );
    const snap = await getDocs(q);
    const docs = snap.docs
      .map((d) => {
        const x = d.data();
        return {
          id: d.id,
          orgId: x.orgId,
          kind: x.kind,
          title: x.title,
          referenceNumber: x.referenceNumber || '',
          department: x.department,
          moduleLink: x.moduleLink,
          status: x.status,
          ownerId: x.ownerId,
          ownerName: x.ownerName,
          updatedBy: x.updatedBy,
          updatedByName: x.updatedByName,
          versionNumber: x.versionNumber,
          isArchived: Boolean(x.isArchived),
          isLocked: Boolean(x.isLocked),
          summary: x.summary || '',
          bodyContent: x.bodyContent || '',
          metadata: x.metadata,
          linkedDocId: x.linkedDocId,
          retentionYears: x.retentionYears || 7,
          collaboratorIds: x.collaboratorIds || [x.ownerId],
          createdAt: toIso(x.createdAt),
          updatedAt: toIso(x.updatedAt),
        } as OfficeDocument;
      })
      .filter((d) => d.orgId === orgId)
      .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
    void cacheDocuments(docs);
    return docs;
  } catch (err) {
    if (isNetworkUnavailable(err)) {
      return getCachedDocuments(orgId);
    }
    handleFirestoreError(err, OperationType.LIST, 'documents');
  }
}

export interface CreateDocInput {
  orgId: string;
  orgCode: string;
  kind: DocumentKind;
  title: string;
  department: string;
  moduleLink: ModuleLink;
  bodyContent: string;
  summary?: string;
  linkedDocId?: string;
  retentionYears?: number;
}

export async function createDocument(actor: SessionActor, input: CreateDocInput): Promise<OfficeDocument> {
  const id = newId('doc');
  const now = new Date().toISOString();
  const refPrefix = input.kind === 'word' ? 'DOC' : input.kind === 'sheet' ? 'WKB' : 'PDF';
  const refNum = `${input.orgCode}/${refPrefix}/${new Date().getFullYear()}/${Math.floor(100 + Math.random() * 899)}`;

  const record: OfficeDocument = {
    id,
    orgId: input.orgId,
    kind: input.kind,
    title: input.title.trim().slice(0, 200) || 'Untitled Document',
    referenceNumber: refNum,
    department: input.department,
    moduleLink: input.moduleLink,
    status: 'Draft',
    ownerId: actor.uid,
    ownerName: actor.displayName,
    updatedBy: actor.uid,
    updatedByName: actor.displayName,
    versionNumber: 1,
    isArchived: false,
    isLocked: false,
    summary: (input.summary || '').slice(0, 400),
    bodyContent: input.bodyContent.slice(0, 450000),
    linkedDocId: input.linkedDocId,
    retentionYears: input.retentionYears || 7,
    collaboratorIds: [actor.uid],
    createdAt: now,
    updatedAt: now,
  };

  if (actor.mode === 'local') {
    const docs = loadLocal<OfficeDocument[]>('documents', []);
    saveLocal('documents', [record, ...docs]);
    saveLocal(`versions_${id}`, [
      {
        id: newId('ver'),
        orgId: input.orgId,
        versionNumber: 1,
        label: 'Initial Version',
        authorId: actor.uid,
        authorName: actor.displayName,
        bodyContent: record.bodyContent,
        summary: 'Initial document created.',
        createdAt: now,
      },
    ]);
    saveLocal(`audit_${id}`, [
      {
        id: newId('aud'),
        orgId: input.orgId,
        actorId: actor.uid,
        actorName: actor.displayName,
        action: 'document.created',
        detail: `Created ${input.kind.toUpperCase()} document "${record.title}".`,
        createdAt: now,
      },
    ]);
    return record;
  }

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    await upsertCachedDocument(record);
    await enqueueSyncOp({ type: 'create_doc', orgId: record.orgId, payload: { record } });
    return record;
  }

  try {
    await setDoc(doc(db, 'documents', id), {
      orgId: record.orgId,
      kind: record.kind,
      title: record.title,
      referenceNumber: record.referenceNumber,
      department: record.department,
      moduleLink: record.moduleLink,
      status: record.status,
      ownerId: record.ownerId,
      ownerName: record.ownerName,
      updatedBy: record.updatedBy,
      updatedByName: record.updatedByName,
      versionNumber: 1,
      isArchived: false,
      isLocked: false,
      summary: record.summary,
      bodyContent: record.bodyContent,
      ...(record.linkedDocId ? { linkedDocId: record.linkedDocId } : {}),
      retentionYears: record.retentionYears,
      collaboratorIds: record.collaboratorIds,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    await setDoc(doc(db, 'documents', id, 'versions', newId('ver')), {
      orgId: record.orgId,
      versionNumber: 1,
      label: 'Initial Version',
      authorId: actor.uid,
      authorName: actor.displayName,
      bodyContent: record.bodyContent,
      summary: 'Initial document created.',
      createdAt: serverTimestamp(),
    });
    await upsertCachedDocument(record);
    await logAuditEvent(actor, record.id, record.orgId, 'document.created', `Created ${record.kind.toUpperCase()} "${record.title}".`);
    return record;
  } catch (err) {
    if (isNetworkUnavailable(err)) {
      await upsertCachedDocument(record);
      await enqueueSyncOp({ type: 'create_doc', orgId: record.orgId, payload: { record } });
      return record;
    }
    handleFirestoreError(err, OperationType.CREATE, `documents/${id}`);
  }
}

export async function saveDocumentContent(
  actor: SessionActor,
  current: OfficeDocument,
  patch: {
    title?: string;
    bodyContent?: string;
    department?: string;
    moduleLink?: ModuleLink;
    summary?: string;
    createVersionLabel?: string;
  },
): Promise<OfficeDocument> {
  const nextVersion = patch.createVersionLabel ? current.versionNumber + 1 : current.versionNumber;
  const now = new Date().toISOString();
  const next: OfficeDocument = {
    ...current,
    title: (patch.title ?? current.title).trim().slice(0, 200) || 'Untitled',
    bodyContent: (patch.bodyContent ?? current.bodyContent).slice(0, 450000),
    department: patch.department ?? current.department,
    moduleLink: patch.moduleLink ?? current.moduleLink,
    summary: (patch.summary ?? current.summary ?? '').slice(0, 400),
    versionNumber: nextVersion,
    updatedBy: actor.uid,
    updatedByName: actor.displayName,
    updatedAt: now,
  };

  if (actor.mode === 'local') {
    const docs = loadLocal<OfficeDocument[]>('documents', []);
    saveLocal(
      'documents',
      docs.map((d) => (d.id === current.id ? next : d)),
    );
    if (patch.createVersionLabel) {
      const vers = loadLocal<DocumentVersion[]>(`versions_${current.id}`, []);
      saveLocal(`versions_${current.id}`, [
        {
          id: newId('ver'),
          orgId: current.orgId,
          versionNumber: nextVersion,
          label: patch.createVersionLabel.slice(0, 120),
          authorId: actor.uid,
          authorName: actor.displayName,
          bodyContent: next.bodyContent,
          summary: next.summary,
          createdAt: now,
        },
        ...vers,
      ]);
      await logAuditEvent(actor, current.id, current.orgId, 'version.saved', `Saved v${nextVersion}: ${patch.createVersionLabel}`);
    }
    clearOfflineDraft(current.id);
    return next;
  }

  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    await upsertCachedDocument(next);
    await enqueueSyncOp({
      type: 'save_doc',
      orgId: current.orgId,
      payload: {
        docId: current.id,
        patch: {
          title: next.title,
          bodyContent: next.bodyContent,
          department: next.department,
          moduleLink: next.moduleLink,
          summary: next.summary,
          versionNumber: nextVersion,
        },
      },
    });
    return next;
  }

  try {
    await updateDoc(doc(db, 'documents', current.id), {
      title: next.title,
      bodyContent: next.bodyContent,
      department: next.department,
      moduleLink: next.moduleLink,
      summary: next.summary,
      versionNumber: nextVersion,
      updatedBy: actor.uid,
      updatedByName: actor.displayName,
      updatedAt: serverTimestamp(),
    });
    if (patch.createVersionLabel) {
      await setDoc(doc(db, 'documents', current.id, 'versions', newId('ver')), {
        orgId: current.orgId,
        versionNumber: nextVersion,
        label: patch.createVersionLabel.slice(0, 120),
        authorId: actor.uid,
        authorName: actor.displayName,
        bodyContent: next.bodyContent,
        summary: next.summary || '',
        createdAt: serverTimestamp(),
      });
      await logAuditEvent(actor, current.id, current.orgId, 'version.saved', `Saved v${nextVersion}: ${patch.createVersionLabel}`);
    }
    await upsertCachedDocument(next);
    clearOfflineDraft(current.id);
    return next;
  } catch (err) {
    await upsertCachedDocument(next);
    if (isNetworkUnavailable(err)) {
      await enqueueSyncOp({
        type: 'save_doc',
        orgId: current.orgId,
        payload: {
          docId: current.id,
          patch: {
            title: next.title,
            bodyContent: next.bodyContent,
            department: next.department,
            moduleLink: next.moduleLink,
            summary: next.summary,
            versionNumber: nextVersion,
          },
        },
      });
      return next;
    }
    saveOfflineDraft({
      docId: current.id,
      baseVersion: current.versionNumber,
      title: next.title,
      bodyContent: next.bodyContent,
      savedAt: now,
    });
    handleFirestoreError(err, OperationType.UPDATE, `documents/${current.id}`);
  }
}

export async function transitionDocumentStatus(
  actor: SessionActor,
  current: OfficeDocument,
  toStatus: LifecycleStatus,
  decision: DocumentApproval['decision'],
  note: string,
): Promise<OfficeDocument> {
  const now = new Date().toISOString();
  const isArchived = toStatus === 'Archive';
  const isLocked = isArchived || toStatus === 'Finalisation' || toStatus === 'Distribution';
  const updated: OfficeDocument = {
    ...current,
    status: toStatus,
    isArchived,
    isLocked,
    updatedBy: actor.uid,
    updatedByName: actor.displayName,
    updatedAt: now,
  };

  if (actor.mode === 'local') {
    const docs = loadLocal<OfficeDocument[]>('documents', []);
    saveLocal('documents', docs.map((d) => (d.id === current.id ? updated : d)));
    const apps = loadLocal<DocumentApproval[]>(`approvals_${current.id}`, []);
    saveLocal(`approvals_${current.id}`, [
      {
        id: newId('apr'),
        orgId: current.orgId,
        actorId: actor.uid,
        actorName: actor.displayName,
        actorRole: actor.role,
        fromStatus: current.status,
        toStatus,
        decision,
        note: note.slice(0, 1000),
        createdAt: now,
      },
      ...apps,
    ]);
    await logAuditEvent(actor, current.id, current.orgId, `workflow.${decision}`, `${current.status} → ${toStatus}${note ? `: ${note}` : ''}`);
    return updated;
  }

  try {
    const isAction2 = toStatus === 'Draft' || toStatus === 'Internal Review' || toStatus === 'Revision';
    await updateDoc(
      doc(db, 'documents', current.id),
      isAction2
        ? {
            status: toStatus,
            updatedBy: actor.uid,
            updatedByName: actor.displayName,
            updatedAt: serverTimestamp(),
          }
        : {
            status: toStatus,
            isArchived,
            isLocked,
            retentionYears: current.retentionYears,
            updatedBy: actor.uid,
            updatedByName: actor.displayName,
            updatedAt: serverTimestamp(),
          },
    );
    await setDoc(doc(db, 'documents', current.id, 'approvals', newId('apr')), {
      orgId: current.orgId,
      actorId: actor.uid,
      actorName: actor.displayName,
      actorRole: actor.role,
      fromStatus: current.status,
      toStatus,
      decision,
      note: note.slice(0, 1000),
      createdAt: serverTimestamp(),
    });
    await logAuditEvent(actor, current.id, current.orgId, `workflow.${decision}`, `${current.status} → ${toStatus}`);
    return updated;
  } catch (err) {
    handleFirestoreError(err, OperationType.UPDATE, `documents/${current.id}/status`);
  }
}

export async function deleteDocument(actor: SessionActor, docId: string): Promise<void> {
  if (actor.mode === 'local') {
    const docs = loadLocal<OfficeDocument[]>('documents', []);
    saveLocal('documents', docs.filter((d) => d.id !== docId));
    return;
  }
  try {
    await deleteDoc(doc(db, 'documents', docId));
  } catch (err) {
    handleFirestoreError(err, OperationType.DELETE, `documents/${docId}`);
  }
}

export async function listVersions(actor: SessionActor, docId: string): Promise<DocumentVersion[]> {
  if (actor.mode === 'local') {
    return loadLocal<DocumentVersion[]>(`versions_${docId}`, []);
  }
  try {
    const q = query(collection(db, 'documents', docId, 'versions'), orderBy('versionNumber', 'desc'), limit(30));
    const snap = await getDocs(q);
    return snap.docs.map((d) => ({ id: d.id, ...d.data(), createdAt: toIso(d.data().createdAt) } as DocumentVersion));
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, `documents/${docId}/versions`);
  }
}

export async function listComments(actor: SessionActor, docId: string): Promise<DocumentComment[]> {
  if (actor.mode === 'local') {
    return loadLocal<DocumentComment[]>(`comments_${docId}`, []);
  }
  try {
    const q = query(collection(db, 'documents', docId, 'comments'), orderBy('createdAt', 'desc'), limit(50));
    const snap = await getDocs(q);
    return snap.docs.map((d) => ({ id: d.id, ...d.data(), createdAt: toIso(d.data().createdAt) } as DocumentComment));
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, `documents/${docId}/comments`);
  }
}

export async function addComment(
  actor: SessionActor,
  docId: string,
  orgId: string,
  input: { text: string; anchorRef?: string; visibility: 'internal' | 'external'; kind: 'comment' | 'suggestion' },
): Promise<DocumentComment> {
  const id = newId('cmt');
  const now = new Date().toISOString();
  const cmt: DocumentComment = {
    id,
    orgId,
    authorId: actor.uid,
    authorName: actor.displayName,
    text: input.text.trim().slice(0, 2000),
    anchorRef: (input.anchorRef || '').slice(0, 120),
    visibility: input.visibility,
    kind: input.kind,
    resolved: false,
    createdAt: now,
  };
  if (actor.mode === 'local') {
    const list = loadLocal<DocumentComment[]>(`comments_${docId}`, []);
    saveLocal(`comments_${docId}`, [cmt, ...list]);
    await logAuditEvent(actor, docId, orgId, `comment.${cmt.kind}`, `Added ${cmt.visibility} ${cmt.kind}.`);
    return cmt;
  }
  try {
    await setDoc(doc(db, 'documents', docId, 'comments', id), {
      orgId: cmt.orgId,
      authorId: cmt.authorId,
      authorName: cmt.authorName,
      text: cmt.text,
      anchorRef: cmt.anchorRef,
      visibility: cmt.visibility,
      kind: cmt.kind,
      resolved: false,
      createdAt: serverTimestamp(),
    });
    await logAuditEvent(actor, docId, orgId, `comment.${cmt.kind}`, `Added ${cmt.visibility} ${cmt.kind}.`);
    return cmt;
  } catch (err) {
    handleFirestoreError(err, OperationType.CREATE, `documents/${docId}/comments/${id}`);
  }
}

export async function toggleCommentResolved(
  actor: SessionActor,
  docId: string,
  commentId: string,
  resolved: boolean,
): Promise<void> {
  if (actor.mode === 'local') {
    const list = loadLocal<DocumentComment[]>(`comments_${docId}`, []);
    saveLocal(`comments_${docId}`, list.map((c) => (c.id === commentId ? { ...c, resolved } : c)));
    return;
  }
  try {
    await updateDoc(doc(db, 'documents', docId, 'comments', commentId), { resolved });
  } catch (err) {
    handleFirestoreError(err, OperationType.UPDATE, `documents/${docId}/comments/${commentId}`);
  }
}

export async function listApprovals(actor: SessionActor, docId: string): Promise<DocumentApproval[]> {
  if (actor.mode === 'local') {
    return loadLocal<DocumentApproval[]>(`approvals_${docId}`, []);
  }
  try {
    const q = query(collection(db, 'documents', docId, 'approvals'), orderBy('createdAt', 'desc'), limit(30));
    const snap = await getDocs(q);
    return snap.docs.map((d) => ({ id: d.id, ...d.data(), createdAt: toIso(d.data().createdAt) } as DocumentApproval));
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, `documents/${docId}/approvals`);
  }
}

export async function listAuditEvents(actor: SessionActor, docId: string): Promise<DocumentAuditEvent[]> {
  if (actor.mode === 'local') {
    return loadLocal<DocumentAuditEvent[]>(`audit_${docId}`, []);
  }
  try {
    const q = query(collection(db, 'documents', docId, 'audit'), orderBy('createdAt', 'desc'), limit(40));
    const snap = await getDocs(q);
    return snap.docs.map((d) => ({ id: d.id, ...d.data(), createdAt: toIso(d.data().createdAt) } as DocumentAuditEvent));
  } catch (err) {
    handleFirestoreError(err, OperationType.LIST, `documents/${docId}/audit`);
  }
}

export async function logAuditEvent(
  actor: SessionActor,
  docId: string,
  orgId: string,
  action: string,
  detail: string,
): Promise<void> {
  const id = newId('aud');
  const now = new Date().toISOString();
  const evt: DocumentAuditEvent = {
    id,
    orgId,
    actorId: actor.uid,
    actorName: actor.displayName,
    action: action.slice(0, 64),
    detail: detail.slice(0, 400),
    createdAt: now,
  };
  if (actor.mode === 'local') {
    const list = loadLocal<DocumentAuditEvent[]>(`audit_${docId}`, []);
    saveLocal(`audit_${docId}`, [evt, ...list]);
    return;
  }
  try {
    await setDoc(doc(db, 'documents', docId, 'audit', id), {
      orgId: evt.orgId,
      actorId: evt.actorId,
      actorName: evt.actorName,
      action: evt.action,
      detail: evt.detail,
      createdAt: serverTimestamp(),
    });
  } catch (err) {
    handleFirestoreError(err, OperationType.CREATE, `documents/${docId}/audit/${id}`);
  }
}

export async function listCorrespondence(actor: SessionActor, orgId: string): Promise<CorrespondenceItem[]> {
  if (actor.mode === 'local') {
    const items = loadLocal<CorrespondenceItem[]>('correspondence', []).filter((c) => c.orgId === orgId);
    void cacheCorrespondence(items);
    return items;
  }
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    return getCachedCorrespondence(orgId);
  }
  try {
    const q = query(collection(db, 'correspondence'), where('ownerId', '==', actor.uid), limit(100));
    const snap = await getDocs(q);
    const items = snap.docs
      .map((d) => ({ id: d.id, ...d.data(), createdAt: toIso(d.data().createdAt), updatedAt: toIso(d.data().updatedAt) } as CorrespondenceItem))
      .filter((c) => c.orgId === orgId);
    void cacheCorrespondence(items);
    return items;
  } catch (err) {
    if (isNetworkUnavailable(err)) return getCachedCorrespondence(orgId);
    handleFirestoreError(err, OperationType.LIST, 'correspondence');
  }
}

export async function createCorrespondence(
  actor: SessionActor,
  item: Omit<CorrespondenceItem, 'id' | 'ownerId' | 'createdAt' | 'updatedAt'>,
): Promise<CorrespondenceItem> {
  const id = newId('corr');
  const now = new Date().toISOString();
  const record: CorrespondenceItem = {
    ...item,
    id,
    ownerId: actor.uid,
    createdAt: now,
    updatedAt: now,
  };
  if (actor.mode === 'local') {
    const list = loadLocal<CorrespondenceItem[]>('correspondence', []);
    saveLocal('correspondence', [record, ...list]);
    void upsertCachedCorrespondence(record);
    return record;
  }
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    await upsertCachedCorrespondence(record);
    await enqueueSyncOp({ type: 'create_corr', orgId: record.orgId, payload: { record } });
    return record;
  }
  try {
    await setDoc(doc(db, 'correspondence', id), {
      orgId: record.orgId,
      direction: record.direction,
      referenceNumber: record.referenceNumber,
      subject: record.subject,
      counterparty: record.counterparty,
      department: record.department,
      status: record.status,
      ...(record.linkedDocId ? { linkedDocId: record.linkedDocId } : {}),
      ownerId: actor.uid,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    void upsertCachedCorrespondence(record);
    return record;
  } catch (err) {
    if (isNetworkUnavailable(err)) {
      await upsertCachedCorrespondence(record);
      await enqueueSyncOp({ type: 'create_corr', orgId: record.orgId, payload: { record } });
      return record;
    }
    handleFirestoreError(err, OperationType.CREATE, `correspondence/${id}`);
  }
}

export async function linkCorrespondenceDoc(
  actor: SessionActor,
  corrId: string,
  linkedDocId: string,
  status: CorrespondenceItem['status'],
): Promise<void> {
  const now = new Date().toISOString();
  if (actor.mode === 'local') {
    const list = loadLocal<CorrespondenceItem[]>('correspondence', []);
    saveLocal(
      'correspondence',
      list.map((c) => (c.id === corrId ? { ...c, linkedDocId, status, updatedAt: now } : c)),
    );
    return;
  }
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    await enqueueSyncOp({ type: 'link_corr', orgId: 'active', payload: { corrId, linkedDocId, status } });
    return;
  }
  try {
    await updateDoc(doc(db, 'correspondence', corrId), {
      linkedDocId,
      status,
      updatedAt: serverTimestamp(),
    });
  } catch (err) {
    if (isNetworkUnavailable(err)) {
      await enqueueSyncOp({ type: 'link_corr', orgId: 'active', payload: { corrId, linkedDocId, status } });
      return;
    }
    handleFirestoreError(err, OperationType.UPDATE, `correspondence/${corrId}`);
  }
}

