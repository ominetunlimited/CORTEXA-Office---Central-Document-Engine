# CORTEXA Office — Firestore Security Specification (Phase 0 TDD)

## 1. Data Invariants
1. Every document, version, comment, approval, audit event, and correspondence item belongs to a valid `orgId`.
2. Users cannot read, list, create, update, or delete records outside organisations where they hold an active membership doc at `/organisations/{orgId}/members/{uid}`.
3. Users cannot spoof `ownerId`, `authorId`, `actorId`, or `updatedBy` to another UID.
4. `createdAt` and `updatedAt` must equal server timestamp `request.time`.
5. Once a document reaches terminal state `status == 'Archive'` (`isArchived == true`), standard users cannot edit content or bypass archive lock.
6. Audit log entries (`/audit/{auditId}`) and version snapshots (`/versions/{versionId}`) are strictly append-only (no update, no delete).
7. PII (`email`) is isolated in `/users/{userId}/private/profile`, readable/writable solely by the owning user.
8. Non-owner members cannot self-escalate their role inside `/organisations/{orgId}/members/{userId}`.

## 2. Dirty Dozen Adversarial Payloads (Must All Yield PERMISSION_DENIED)
1. **Cross-Tenant Read:** User in `org-alpha` runs `getDoc(doc(db, 'documents', 'doc-in-org-beta'))`.
2. **Unfiltered List Scrape:** Authenticated user runs `getDocs(collection(db, 'documents'))` without matching `ownerId`/`collaboratorIds` or org membership.
3. **Owner Spoofing on Create:** User `uid-A` creates `/documents/d1` with `ownerId: 'uid-B'`.
4. **Shadow Field Injection:** User `uid-A` creates `/documents/d1` with extra unexpected key `isVerifiedAdmin: true`.
5. **Unverified Email Write:** Authenticated token with `email_verified: false` attempts to create a document or organisation.
6. **Privilege Escalation on Membership:** User with `role: 'staff'` updates `/organisations/org-1/members/{uid}` to `role: 'admin'`.
7. **Post-Archive Content Mutation:** Owner updates `bodyContent` on a document with `status: 'Archive'`.
8. **Audit Log Tampering:** Owner attempts `updateDoc` or `deleteDoc` on `/documents/d1/audit/a1`.
9. **Version Snapshot Tampering:** Owner attempts `updateDoc` or `deleteDoc` on `/documents/d1/versions/v1`.
10. **ID Poisoning:** Client writes to `/documents/${'x'.repeat(200)}`.
11. **Client-Forged Timestamp:** Client creates `/documents/d1` with `createdAt: new Date('2020-01-01')`.
12. **PII Cross-User Read:** User `uid-A` attempts `getDoc(doc(db, 'users', 'uid-B', 'private', 'profile'))`.
