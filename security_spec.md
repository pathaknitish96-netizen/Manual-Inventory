# Security Specification — Manual Inventory

## 1. Data Invariants
1. **Master Admin Approval & Isolation Gate**: Every newly signed-in user (except the single verified bootstrapped Master Admin `pathaknitish96@gmail.com`) MUST be created with `role: "pending"` and `active: false`. Pending, rejected, and inactive users (`role == 'pending'`, `active != true`, or `status != 'approved'`) have zero read or write access to any inventory or master collection.
2. **Self-Modification Prohibited & Master Admin User Control**: Users can only update their own `lastActiveAt` / `displayName` / `updatedAt` heartbeat without altering `uid`, `email`, `createdAt`, `role`, `active`, or `status`. Only **Master Admin** can list users, approve, reject, deactivate, reactivate, or assign/change user roles (`master_admin` target accounts are protected from demotion).
3. **4-Tier Role Hierarchy**:
   - `master_admin`: Full access across all modules, user approvals/roles, cleanup, backup/restore/reset, and audit logs.
   - `admin`: Full operational inventory access (Material Master, Stock adjustments/overwrites, Diesel, Employees, Equipment–Vehicles, Excel/CSV imports, JSON backup/restore, master deletions); cannot approve/manage users, modify Master Admin, or access Master Admin cleanup/reset.
   - `operator`: Operational data entry and bulk Excel/CSV uploads (create/update Material Master, Material Stock additions & initial 0-stock opening, Material Issues, Diesel Stock additions/adjustments, Diesel Issues & saved-template Excel uploads, Employee & Equipment–Vehicle create/update); cannot approve/manage users, delete masters, overwrite non-zero material opening stock, adjust negative material stock, or modify/delete immutable audit history.
   - `viewer`: Strictly read-only access across authorized store dashboards, stocks, and reports; cannot create, update, upload, import, or delete any records.
4. **Bidirectional Atomic Stock Audit Lock**:
   - Material stock decrements (`materials/{id}`) are ONLY permitted when coupled in the same atomic transaction with a brand-new `materialIssues/{lastTxId}` document (`!exists(...) && existsAfter(...)`).
   - Material stock additions/openings/adjustments (`materials/{id}`) are ONLY permitted when coupled with a brand-new `stockMovements/{lastTxId}` document with exact math (`previousStock + quantityDelta == newStock >= 0`); non-zero opening overwrites and negative adjustments remain restricted to Admin/Master Admin.
   - Diesel tank balance decrements (`dieselLedger/main`) are ONLY permitted when coupled with a brand-new `dieselIssues/{lastTxId}` document.
   - Diesel tank openings/additions/adjustments (`dieselLedger/main`) are ONLY permitted when coupled with a brand-new `dieselStockEntries/{lastTxId}` document with exact math and non-negative resulting balance.
5. **Immutable Transaction Ledgers**: `materialIssues`, `stockMovements`, `dieselStockEntries`, and `dieselIssues` cannot be updated or deleted once created (even by Master Admin).
6. **PII Isolation**: `users/{uid}` `list` is restricted to Master Admin; `get` is restricted to verified owner (`uid`) or Master Admin.

## 2. Dirty Dozen Adversarial Payloads
1. Unauthenticated or unverified read/write to any collection.
2. Newly signed-in Google user attempting to register with `role: "operator"` or `active: true` instead of `pending` + `active: false`.
3. Pending, rejected, or inactive user (e.g., `pathaknitish70@gmail.com`) attempting to read/list `materials`, `employees`, `materialIssues`, `dieselLedger`, `dieselIssues`, or `stockMovements`.
4. User attempting to update their own `users/{uid}` doc to activate themselves or elevate role.
5. Administrator or Store Operator attempting to list `users`, approve/reject/deactivate users, or modify `master_admin`.
6. `viewer` user attempting to create an employee, material, mapping, or issue record.
7. `operator` attempting to decrement `materials/{id}.currentStock` directly without creating a new `materialIssues/{lastTxId}` record, or reuse an existing `lastTxId`.
8. `operator` attempting to overwrite non-zero `openingStock` or apply negative `adjustment` on `materials/{id}`, or delete `employees`, `materials`, or `equipmentVehicles`.
9. `operator` attempting to decrement `dieselLedger/main.availableBalance` directly without creating a new `dieselIssues/{lastTxId}` record, or modify diesel without `dieselStockEntries/{lastTxId}`.
10. Negative stock write (`currentStock < 0` or `availableBalance < 0`).
11. Shadow field injection on any write payload (rejected by `keys().hasOnly(...)`).
12. Timestamp forgery (`createdAt != request.time` or `updatedAt != request.time`) or immutable audit record update/delete.

