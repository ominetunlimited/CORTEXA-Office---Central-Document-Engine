import { MemberRole, OfficeDocument, SessionActor } from '../types/office';

/**
 * Host identity contract representing the single authenticated CORTEXA session.
 * When integrated into the authoritative CORTEXA_Office repository, map the host
 * app's existing session context directly into this interface — do NOT introduce
 * a second login screen, duplicate registration flow, or conflicting user ID.
 */
export interface CortexaHostIdentity {
  uid: string;
  displayName: string;
  email: string;
  mode: 'firebase' | 'local';
  role?: MemberRole;
  department?: string;
}

const APPROVER_ROLES: ReadonlySet<MemberRole> = new Set([
  'admin',
  'executive',
  'reviewer',
  'secretary',
]);

/**
 * Single identity mapping entry point for the Central Document Engine.
 * Inherits the authenticated user's UID, display name, email, role, and department.
 */
export function mapHostIdentityToActor(identity: CortexaHostIdentity): SessionActor {
  return {
    uid: identity.uid,
    displayName: identity.displayName.trim() || identity.email.split('@')[0] || 'Authenticated Officer',
    email: identity.email,
    mode: identity.mode,
    // Default safely to least privilege until verified org membership is loaded.
    role: identity.role ?? 'staff',
    department: identity.department ?? 'Administration & Secretariat',
  };
}

/** Matches `isOrgApprover(orgId)` in firestore.rules. */
export function canApproveRole(role: MemberRole): boolean {
  return APPROVER_ROLES.has(role);
}

/** Matches `isOrgAdmin(orgId)` in firestore.rules. */
export function canAdminOrg(role: MemberRole): boolean {
  return role === 'admin';
}

/**
 * Client-side tenant & collaborator guard preventing URL/ID manipulation.
 * Server-side enforcement remains authoritative in firestore.rules.
 */
export function canAccessDocument(
  actor: SessionActor | null,
  activeOrgId: string | null,
  doc: OfficeDocument | null | undefined,
): boolean {
  if (!actor || !activeOrgId || !doc) return false;
  if (doc.orgId !== activeOrgId) return false;
  if (actor.mode === 'local') return true;
  if (actor.role === 'admin') return true;
  return doc.ownerId === actor.uid || doc.collaboratorIds.includes(actor.uid);
}

/**
 * Client-side edit guard mirroring Action 1 in firestore.rules.
 */
export function canEditDocument(
  actor: SessionActor | null,
  activeOrgId: string | null,
  doc: OfficeDocument | null | undefined,
): boolean {
  if (!canAccessDocument(actor, activeOrgId, doc) || !doc || !actor) return false;
  if (doc.isArchived || doc.isLocked) return false;
  if (actor.mode === 'local' || actor.role === 'admin') return true;
  return doc.ownerId === actor.uid || doc.collaboratorIds.includes(actor.uid);
}

/**
 * Client-side delete guard mirroring `allow delete` in firestore.rules.
 */
export function canDeleteDocument(
  actor: SessionActor | null,
  activeOrgId: string | null,
  doc: OfficeDocument | null | undefined,
): boolean {
  if (!canAccessDocument(actor, activeOrgId, doc) || !doc || !actor) return false;
  if (doc.isArchived) return false;
  return actor.role === 'admin' || doc.ownerId === actor.uid;
}
