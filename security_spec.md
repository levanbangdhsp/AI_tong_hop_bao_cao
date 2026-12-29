# Security Specification & Payload-First TDD

## 1. Data Invariants
1. Every document lives under `/users/{userId}` and carries `ownerId == request.auth.uid`.
2. Users must be authenticated with verified email (`request.auth.token.email_verified == true`) to read or write any document.
3. No blanket `/users` reads or `list` queries exist; `/users/{userId}` (which stores PII `email`) is strictly `get`/`create`/`update` by `isOwner(userId)` only.
4. Subcollections (`/reports`, `/vaultItems`, `/templates`) enforce the Master Gate (`hasValidUserParent(userId)` on `get`, `create`, `update`, `delete`) and `resource.data.ownerId == request.auth.uid` on `list`.
5. All document IDs (`userId`, `reportId`, `vaultId`) match `^[a-zA-Z0-9_\-]+$` and are bounded `<= 128` chars.
6. All strings have explicit `.size()` bounds; all lists have explicit `.size()` bounds; `createdAt` is immutable and equals `request.time` on create; `updatedAt == request.time` on create and update.
7. Updates use action-based `affectedKeys().hasOnly(...)` gates; reports in `'Đã duyệt'` state can only transition status back to `'Cần rà soát'` before content edits are permitted.

## 2. The "Dirty Dozen" Attack Payloads (All Must Return `PERMISSION_DENIED`)
1. **Unauthenticated read**: `GET /users/u1/reports/r1` without `auth` -> DENIED.
2. **Cross-user read**: `GET /users/u1/reports/r1` as `u2` -> DENIED.
3. **Unverified email write**: `CREATE /users/u1` with `email_verified: false` -> DENIED.
4. **UID spoofing on create**: `CREATE /users/u1/reports/r1` as `u1` with `{ ownerId: "u2", ... }` -> DENIED.
5. **Shadow / ghost field injection**: `CREATE /users/u1` with `{ ownerId: "u1", ..., isAdmin: true }` -> DENIED.
6. **Oversized ID poisoning**: `CREATE /users/u1/reports/${'a'.repeat(200)}` -> DENIED (`isValidId`).
7. **Invalid regex ID traversal**: `CREATE /users/u1/reports/bad.id$1` -> DENIED (`isValidId`).
8. **Missing parent user document (Orphaned write)**: `CREATE /users/u1/reports/r1` when `/users/u1` does not exist -> DENIED (`hasValidUserParent`).
9. **Client timestamp forgery**: `CREATE /users/u1/reports/r1` with `createdAt` != `request.time` -> DENIED.
10. **Immutable `createdAt` / `ownerId` tamper on update**: `UPDATE /users/u1/reports/r1` modifying `createdAt` or `ownerId` -> DENIED.
11. **Content edit while report is `'Đã duyệt'`**: `UPDATE /users/u1/reports/r1` changing `rows` when `existing().status == 'Đã duyệt'` -> DENIED.
12. **Blanket list query on `/users` or unowned `/reports`**: `LIST /users` or `LIST /users/u1/reports` as `u2` -> DENIED.
