# Security Specification — Manual Inventory

## 1. Data Invariants
1. **Verified Staff Only**: All read and write operations require Firebase Authentication with `email_verified == true` and an active staff record (or bootstrapped admin).
2. **RBAC Enforcement**: Only `admin` users can assign roles, deactivate users, adjust material stock directly, add/reset diesel stock, or delete master records. Operators (`operator`) cannot self-promote to `admin`.
3. **Immutable Audit Trail**: `materialIssues`, `stockMovements`, `dieselStockEntries`, and `dieselIssues` cannot be updated or deleted once recorded.
4. **Atomic Stock Integrity**: Every `materialIssues` creation must atomically decrement `materials/{materialId}.currentStock` by the issued quantity without going negative. Every `dieselIssues` creation must atomically decrement `dieselLedger/main.availableBalance` without going negative.
5. **One-to-One Equipment & Vehicle Uniqueness**: Every `equipmentVehicles` document requires corresponding `equipmentIndex` and `vehicleIndex` lock records written in the same transaction.
6. **PII Isolation**: User email addresses inside `users/{uid}` are only readable by the document owner or an `admin`.

## 2. Dirty Dozen Adversarial Payloads
1. Unauthenticated read/write to `materials`.
2. Unverified email user attempting to create an `employees` document.
3. Self-privilege escalation: user creating `users/{uid}` with `role: "admin"` when not bootstrapped admin.
4. Operator updating their own `users/{uid}` `role` field to `"admin"`.
5. Shadow field injection: creating `materials/{id}` with extra ghost field `isVerified: true`.
6. Operator deleting an `employees/{id}` or `materials/{id}` document.
7. Negative stock write: updating `materials/{id}` with `currentStock: -5`.
8. Non-atomic issue spoof: creating `materialIssues/{id}` without decrementing `materials/{id}.currentStock`.
9. Non-atomic diesel issue spoof: creating `dieselIssues/{id}` without decrementing `dieselLedger/main.availableBalance`.
10. Operator adding diesel stock to `dieselLedger/main` or `dieselStockEntries`.
11. Timestamp forgery: creating `materialIssues/{id}` with a client-backdated `createdAt` instead of `request.time`.
12. Path ID poisoning: creating a document with a >128-character or invalid-character ID.
