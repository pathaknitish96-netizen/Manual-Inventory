# Security Specification — Manual Inventory

## 1. Data Invariants
1. **Admin Approval Gate**: Every newly signed-in user (except the single verified bootstrapped Master Admin `pathaknitish96@gmail.com`) MUST be created with `role: "pending"` and `active: false`. Pending/inactive users have zero read or write access to any store collections.
2. **Self-Modification Prohibited**: No user can update their own `users/{uid}` document (`request.auth.uid != uid` on update). Only Master Admin can assign/revoke `admin` roles; Administrators can approve/manage `operator`, `viewer`, and `pending` users only.
3. **4-Tier Role Hierarchy**:
   - `master_admin`: Full access.
   - `admin`: Permitted administrative operations (stock adjustments, diesel stock, bulk imports, master deletions, operator/viewer approvals).
   - `operator`: Material/Diesel issue transactions and manual master create/edit (with zero initial stock).
   - `viewer`: Strictly read-only access across store collections.
4. **Bidirectional Atomic Stock Audit Lock**:
   - Material stock decrements (`materials/{id}`) are ONLY permitted when coupled in the same atomic transaction with a brand-new `materialIssues/{lastTxId}` document (`!exists(...) && existsAfter(...)`).
   - Material stock additions/adjustments are ONLY permitted for Admin/Master Admin when coupled with a brand-new `stockMovements/{lastTxId}` document.
   - Diesel tank balance decrements (`dieselLedger/main`) are ONLY permitted when coupled with a brand-new `dieselIssues/{lastTxId}` document.
   - Diesel tank openings/additions/adjustments are ONLY permitted for Admin/Master Admin when coupled with a brand-new `dieselStockEntries/{lastTxId}` document.
5. **Immutable Transaction Ledgers**: `materialIssues`, `stockMovements`, `dieselStockEntries`, and `dieselIssues` cannot be updated or deleted once created.
6. **PII Isolation**: `users/{uid}` reads are restricted to the owner (`get`) or Admin/Master Admin (`get`, `list`).

## 2. Dirty Dozen Adversarial Payloads
1. Unauthenticated read or write to any collection.
2. Newly signed-in Google user attempting to register with `role: "operator"` or `active: true` instead of `pending` + `active: false`.
3. User attempting to update their own `users/{uid}` doc to activate themselves or elevate role.
4. Administrator attempting to promote a user to `admin` or `master_admin`, or modify `master_admin`.
5. `viewer` user attempting to create an employee, material, mapping, or issue record.
6. `operator` attempting to decrement `materials/{id}.currentStock` directly without creating a new `materialIssues/{lastTxId}` record.
7. `operator` attempting to reuse an existing `materialIssues/{txId}` ID via `lastTxId` to replay a stock deduction.
8. `operator` attempting to decrement `dieselLedger/main.availableBalance` directly without creating a new `dieselIssues/{lastTxId}` record.
9. `operator` attempting to delete `employees`, `materials`, or `equipmentVehicles`, or adjust `openingStock`.
10. Negative stock write (`currentStock < 0` or `availableBalance < 0`).
11. Shadow field injection on any write payload (rejected by `keys().hasOnly(...)`).
12. Timestamp forgery (`createdAt != request.time` or `updatedAt != request.time`).
