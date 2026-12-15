# Security Summary

**Reviewed Files**: 23
**Issues Resolved**: 6

### Issues Resolved
| Area | File | Line | What Was Happening | Impact | Status | How It Was Fixed |
|---|---|---|---|---|---|---|
| Self-Registration Status & Timestamp Validation | `firestore.rules` | 367 | Non-bootstrap account creation checked `role == 'pending'` and `active == false`, but allowed optional `status` to be initialized as `rejected`/`inactive` or `lastActiveAt` to carry a client-chosen timestamp via direct SDK requests. | Low | Fixed | Required `lastActiveAt == request.time` (when provided) and constrained `status` on create to `'pending'` (or `'approved'` for the verified bootstrapped Master Admin). |
| Account Heartbeat Profile Immutability | `firestore.rules` | 388 | Owner profile updates allowed changing `displayName` alongside `lastActiveAt` and `updatedAt`, letting unapproved or deactivated users spoof their display name in the Master Admin approval queue. | Medium | Fixed | Restricted owner heartbeat updates strictly to `['lastActiveAt', 'updatedAt']` while reserving `displayName` updates to Master Admin management actions. |
| Initial Stock Audit Type Enforcement | `firestore.rules` | 508 | Creating a new material with non-zero opening stock verified `stockMovements` balances and IDs, but did not restrict `movementType` strictly to `'opening'`. | Low | Fixed | Enforced `movementType == 'opening'` on the linked `stockMovements` record when creating a material with initial stock. |
| Assigned Owner List Validation | `firestore.rules` | 153 | `isValidAllowedOwnersList` validated only the first and last element in `allowedOwnerUids`, leaving middle entries (`1..8`) unchecked against valid ID rules. | Low | Fixed | Expanded `isValidAllowedOwnersList` to validate every slot from index `0` through `9` with `isValidId(...)` while remaining non-recursive and well below the expression budget. |
| Diesel Opening Balance Alignment | `src/services/inventoryService.ts` | 935 | Setting an initial `opening` diesel stock on an existing `0`-opening tank computed `openingStock + totalAdded - totalIssued` instead of `availableBalance + qty`, which could diverge from Security Rules after prior negative adjustments. | Low | Fixed | Updated opening calculation in `recordDieselStockEntry` to `roundQty(availableBalance + qty)`, keeping client transactions aligned with `prev.availableBalance + entry.quantity`. |
| CI Workflow Step Labeling | `.github/workflows/firestore-rules-tests.yml` | 73 | The GitHub Actions test step title still said `10` tests even after expanding the suite to 14 UID-isolation and RBAC runtime tests. | Low | Fixed | Updated workflow step label to `Run all 14 Firestore Security Rules runtime tests`. |

### Safeguards Verified
| Area | File | How It's Protected |
|---|---|---|
| Master Admin & Bootstrap Authority | `firestore.rules`, `src/App.tsx` | Verified `pathaknitish96@gmail.com` (`email_verified == true`) retains full access across all collections and is the sole account able to list `/users`, approve/reject/deactivate staff, assign `allowedOwnerUids` scopes, publish shared import templates, and run Safe Ownership Migration. |
| Strict UID Data Isolation | `firestore.rules`, `src/App.tsx`, `src/services/inventoryService.ts` | Every Store Operator reads and writes strictly within `ownerUid == request.auth.uid`; Master Admin alone has global cross-operator access; legacy unscoped documents are hidden from non-Master-Admin roles until migrated. |
| Admin & Viewer Scoped Access | `firestore.rules`, `src/App.tsx`, `src/components/UserManagement.tsx` | `admin` and `viewer` default to their own UID and access other operators only when explicitly assigned by Master Admin in `allowedOwnerUids` (max 10); `viewer` remains strictly read-only (`allowViewer == true` only on read helpers). |
| Pending, Rejected & Inactive Isolation | `firestore.rules`, `src/App.tsx`, `src/components/AuthGate.tsx` | `isActiveProfileDoc()` requires `active == true` and `status == 'approved'` (and `role != 'pending'`), denying all reads/writes across every inventory collection for `pathaknitish70@gmail.com` and any pending/rejected/inactive account; `App.tsx` synchronously clears all React state on auth transitions. |
| Shared Diesel & Module Templates + Personal Mappings | `firestore.rules`, `src/lib/importTemplatesStore.ts`, `src/components/UniversalImportWizard.tsx` | Master Admin-published shared templates live in `/sharedImportTemplates` in Firestore (readable by active Operator/Admin when `published == true`, writable only by Master Admin); personal custom mappings and custom fields stay isolated per UID in `localStorage`. |
| Atomic Stock & Immutable Audit History | `firestore.rules`, `src/services/inventoryService.ts` | Bidirectional `exists` / `existsAfter` / `getAfter` locks bind every stock decrement or balance change to a brand-new `materialIssues`, `stockMovements`, `dieselIssues`, or `dieselStockEntries` document with same-owner cross-document checks and non-negative balances; updates/deletes are denied on all 4 transaction collections (except Master Admin's one-time `ownerUid`-only legacy stamp). |
| Safe Non-Destructive Migration | `firestore.rules`, `src/lib/ownershipMigration.ts`, `src/components/OwnershipMigrationPanel.tsx` | Dry-Run classifies records into Already Scoped, Confident, Unresolved, and Conflicting; never assigns Master Admin UID to unverified records; preserves balances, timestamps, history, and legacy `dieselLedger/main`. |
| CI Emulator Verification Workflow | `.github/workflows/firestore-rules-tests.yml` | Runs Node 22 + Temurin Java 25, TypeScript checks, `eslint firestore.rules`, Vite production build, and all 14 Firestore Emulator security test scenarios automatically on push/PR/manual dispatch. |

## PoC Verification

### Unapproved Owner Display Name & Registration State Spoofing
#### Summary
| Field | Value |
|---|---|
| Issue Type | Direct Firestore SDK Profile Field Manipulation |
| Impact | Medium |
| Affected File | `firestore.rules:367-418` |
| Test Scenario | A pending signed-in user calls `db.doc('users/uid_pending').update({ displayName: 'Master Admin', lastActiveAt: serverTimestamp(), updatedAt: serverTimestamp() })` directly via the Firestore SDK. |

#### How It Was Fixed
Removed `'displayName'` from the owner heartbeat `affectedKeys().hasOnly(...)` allowlist and constrained `status` and `lastActiveAt` during self-registration `create`.

#### Step-by-Step Trace
| Step | What Happens in the Code | Outcome |
|---|---|---|
| 1 | Signed-in pending user submits an SDK `update` changing `displayName` alongside `lastActiveAt` and `updatedAt`. | Request enters `match /users/{uid}` `allow update`. |
| 2 | Owner branch evaluates `incoming().diff(existing()).affectedKeys().hasOnly(['lastActiveAt', 'updatedAt'])`. | Returns `false` because `'displayName'` is in `affectedKeys()`. |
| 3 | Master Admin branch evaluates `isMasterAdmin() && request.auth.uid != uid`. | Returns `false` for non-Master Admin and self updates. |
| 4 | Final result | **Handled Safely (`PERMISSION_DENIED`)** |

#### Conclusion
**Fix Verified** - Verified by Test 6 in `firestore.rules.test.ts`; pending, rejected, inactive, and standard staff accounts can update only their `lastActiveAt` heartbeat and cannot alter `displayName`, `role`, `active`, `status`, or `allowedOwnerUids`.

### Assigned Owner List Middle-Element Tampering
#### Summary
| Field | Value |
|---|---|
| Issue Type | Partial List Validation on Access Scope Assignment |
| Impact | Low |
| Affected File | `firestore.rules:153-166` |
| Test Scenario | A write attempt sets `allowedOwnerUids: ['uid_operator', 'bad/uid', 'uid_operator2']` where an invalid UID path segment sits at index 1 rather than the first or last position. |

#### How It Was Fixed
Updated `isValidAllowedOwnersList(listVal)` to explicitly check every element up to index `9` with `isValidId(listVal[i])` rather than only index `0` and `listVal.size() - 1`.

#### Step-by-Step Trace
| Step | What Happens in the Code | Outcome |
|---|---|---|
| 1 | Profile update includes `allowedOwnerUids: ['uid_operator', 'bad/uid', 'uid_operator2']`. | `isValidUserProfile` invokes `isValidAllowedOwnersList(data.allowedOwnerUids)`. |
| 2 | Index 1 check evaluates `listVal.size() <= 1 \|\| isValidId(listVal[1])`. | `isValidId('bad/uid')` fails the `^[a-zA-Z0-9_\\-]+$` check. |
| 3 | Final result | **Handled Safely (`PERMISSION_DENIED`)** |

#### Conclusion
**Fix Verified** - Verified by Test 12 in `firestore.rules.test.ts`.
