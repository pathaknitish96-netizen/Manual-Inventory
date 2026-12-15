import { normalizeCodeKey } from './dateFilter';
import type { OwnershipMigrationExecutionInput } from '../services/inventoryService';
import type {
  DieselIssue,
  DieselLedger,
  DieselStockEntry,
  Employee,
  EquipmentVehicleMapping,
  Material,
  MaterialIssue,
  StockMovement,
  UserProfile,
} from '../types/inventory';

export type MigrationBucket =
  | 'alreadyScoped'
  | 'confident'
  | 'unresolved'
  | 'conflicting';

export type MigrationCollectionName =
  | 'employees'
  | 'materials'
  | 'equipmentVehicles'
  | 'materialIssues'
  | 'stockMovements'
  | 'dieselStockEntries'
  | 'dieselIssues'
  | 'dieselLedger';

export interface MigrationRecordItem {
  id: string;
  collection: MigrationCollectionName;
  label: string;
  bucket: MigrationBucket;
  proposedOwnerUid?: string;
  proposedOwnerEmail?: string;
  reason: string;
}

export interface CollectionDryRunSummary {
  collection: MigrationCollectionName;
  label: string;
  total: number;
  alreadyScoped: number;
  confident: number;
  unresolved: number;
  conflicting: number;
}

export interface OwnerProposedBreakdown {
  ownerUid: string;
  email: string;
  displayName: string;
  totalRecords: number;
  byCollection: Partial<Record<MigrationCollectionName, number>>;
}

export interface OwnershipDryRunReport {
  generatedAt: string;
  totals: {
    total: number;
    alreadyScoped: number;
    confident: number;
    unresolved: number;
    conflicting: number;
  };
  collectionSummaries: CollectionDryRunSummary[];
  proposedOwners: OwnerProposedBreakdown[];
  records: MigrationRecordItem[];
  executionPlan: OwnershipMigrationExecutionInput;
}

interface VerifiedClaim {
  ok: true;
  uid: string;
  email: string;
  displayName: string;
}

interface FailedClaim {
  ok: false;
  bucket: 'unresolved' | 'conflicting';
  reason: string;
}

function verifyUserClaim(
  uid: string | undefined,
  email: string | undefined,
  usersByUid: Map<string, UserProfile>
): VerifiedClaim | FailedClaim {
  const cleanUid = (uid || '').trim();
  if (!cleanUid) {
    return {
      ok: false,
      bucket: 'unresolved',
      reason: 'Missing creator / performer UID on legacy record',
    };
  }
  const profile = usersByUid.get(cleanUid);
  if (!profile) {
    return {
      ok: false,
      bucket: 'unresolved',
      reason: `UID "${cleanUid}" not found in registered users collection`,
    };
  }
  const cleanEmail = (email || '').trim().toLowerCase();
  if (cleanEmail && profile.email.trim().toLowerCase() !== cleanEmail) {
    return {
      ok: false,
      bucket: 'conflicting',
      reason: `Record email "${email}" mismatches users/${cleanUid} email "${profile.email}"`,
    };
  }
  return {
    ok: true,
    uid: cleanUid,
    email: profile.email,
    displayName: profile.displayName,
  };
}

export function buildOwnershipDryRunReport(input: {
  users: UserProfile[];
  employees: Employee[];
  materials: Material[];
  mappings: EquipmentVehicleMapping[];
  materialIssues: MaterialIssue[];
  stockMovements: StockMovement[];
  dieselStockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  dieselLedgers: DieselLedger[];
}): OwnershipDryRunReport {
  const usersByUid = new Map(input.users.map((u) => [u.uid, u]));
  const records: MigrationRecordItem[] = [];

  const executionPlan: OwnershipMigrationExecutionInput = {
    employees: [],
    materials: [],
    equipmentVehicles: [],
    materialIssues: [],
    stockMovements: [],
    dieselStockEntries: [],
    dieselIssues: [],
    dieselLedgerCopy: null,
  };

  // Track effective owner (existing OR confidently identified) for parent-child consistency checks
  const effectiveEmployeeOwner = new Map<string, string>();
  const effectiveMaterialOwner = new Map<string, string>();
  const effectiveMappingOwner = new Map<string, string>();

  // Detect employeeKey collisions per candidate ownerUid
  const occupiedEmpKeysByOwner = new Map<string, string>();
  for (const emp of input.employees) {
    if (emp.ownerUid) {
      effectiveEmployeeOwner.set(emp.id, emp.ownerUid);
      const key = `${emp.ownerUid}__${emp.employeeKey || normalizeCodeKey(emp.employeeCode)}`;
      occupiedEmpKeysByOwner.set(key, emp.id);
    }
  }

  for (const emp of input.employees) {
    const label = `${emp.employeeCode} · ${emp.employeeName}`;
    if (emp.ownerUid) {
      records.push({
        id: emp.id,
        collection: 'employees',
        label,
        bucket: 'alreadyScoped',
        proposedOwnerUid: emp.ownerUid,
        proposedOwnerEmail: usersByUid.get(emp.ownerUid)?.email,
        reason: 'Already has ownerUid',
      });
      continue;
    }

    const claim = verifyUserClaim(emp.createdBy, undefined, usersByUid);
    if (!claim.ok) {
      records.push({
        id: emp.id,
        collection: 'employees',
        label,
        bucket: claim.bucket,
        reason: claim.reason,
      });
      continue;
    }

    const empKey = emp.employeeKey || normalizeCodeKey(emp.employeeCode);
    const scopedIdx = `${claim.uid}__${empKey}`;
    const existingOwnerDoc = occupiedEmpKeysByOwner.get(scopedIdx);
    if (existingOwnerDoc && existingOwnerDoc !== emp.id) {
      records.push({
        id: emp.id,
        collection: 'employees',
        label,
        bucket: 'conflicting',
        reason: `Scoped employee key "${emp.employeeCode}" already exists for ${claim.email} (${existingOwnerDoc})`,
      });
      continue;
    }

    occupiedEmpKeysByOwner.set(scopedIdx, emp.id);
    effectiveEmployeeOwner.set(emp.id, claim.uid);
    executionPlan.employees.push({
      id: emp.id,
      ownerUid: claim.uid,
      employeeCode: emp.employeeCode,
      employeeKey: empKey,
    });
    records.push({
      id: emp.id,
      collection: 'employees',
      label,
      bucket: 'confident',
      proposedOwnerUid: claim.uid,
      proposedOwnerEmail: claim.email,
      reason: `Verified createdBy UID (${claim.email})`,
    });
  }

  // Materials
  for (const mat of input.materials) {
    const label = `${mat.materialCode} · ${mat.description}`;
    if (mat.ownerUid) {
      effectiveMaterialOwner.set(mat.id, mat.ownerUid);
      records.push({
        id: mat.id,
        collection: 'materials',
        label,
        bucket: 'alreadyScoped',
        proposedOwnerUid: mat.ownerUid,
        proposedOwnerEmail: usersByUid.get(mat.ownerUid)?.email,
        reason: 'Already has ownerUid',
      });
      continue;
    }

    const claim = verifyUserClaim(mat.createdBy, undefined, usersByUid);
    if (!claim.ok) {
      records.push({
        id: mat.id,
        collection: 'materials',
        label,
        bucket: claim.bucket,
        reason: claim.reason,
      });
      continue;
    }

    effectiveMaterialOwner.set(mat.id, claim.uid);
    executionPlan.materials.push({ id: mat.id, ownerUid: claim.uid });
    records.push({
      id: mat.id,
      collection: 'materials',
      label,
      bucket: 'confident',
      proposedOwnerUid: claim.uid,
      proposedOwnerEmail: claim.email,
      reason: `Verified createdBy UID (${claim.email})`,
    });
  }

  // Equipment-Vehicle Mappings
  const occupiedEqKeysByOwner = new Map<string, string>();
  const occupiedVehKeysByOwner = new Map<string, string>();
  for (const map of input.mappings) {
    if (map.ownerUid) {
      effectiveMappingOwner.set(map.id, map.ownerUid);
      const eqK = `${map.ownerUid}__${map.equipmentKey || normalizeCodeKey(map.equipmentNumber)}`;
      const vehK = `${map.ownerUid}__${map.vehicleKey || normalizeCodeKey(map.vehicleNumber)}`;
      occupiedEqKeysByOwner.set(eqK, map.id);
      occupiedVehKeysByOwner.set(vehK, map.id);
    }
  }

  for (const map of input.mappings) {
    const label = `${map.equipmentNumber} ↔ ${map.vehicleNumber}`;
    if (map.ownerUid) {
      records.push({
        id: map.id,
        collection: 'equipmentVehicles',
        label,
        bucket: 'alreadyScoped',
        proposedOwnerUid: map.ownerUid,
        proposedOwnerEmail: usersByUid.get(map.ownerUid)?.email,
        reason: 'Already has ownerUid',
      });
      continue;
    }

    const claim = verifyUserClaim(map.createdBy, undefined, usersByUid);
    if (!claim.ok) {
      records.push({
        id: map.id,
        collection: 'equipmentVehicles',
        label,
        bucket: claim.bucket,
        reason: claim.reason,
      });
      continue;
    }

    const eqKey = map.equipmentKey || normalizeCodeKey(map.equipmentNumber);
    const vehKey = map.vehicleKey || normalizeCodeKey(map.vehicleNumber);
    const existingEqDoc = occupiedEqKeysByOwner.get(`${claim.uid}__${eqKey}`);
    const existingVehDoc = occupiedVehKeysByOwner.get(`${claim.uid}__${vehKey}`);
    if ((existingEqDoc && existingEqDoc !== map.id) || (existingVehDoc && existingVehDoc !== map.id)) {
      records.push({
        id: map.id,
        collection: 'equipmentVehicles',
        label,
        bucket: 'conflicting',
        reason: `Scoped equipment/vehicle key collision for ${claim.email}`,
      });
      continue;
    }

    occupiedEqKeysByOwner.set(`${claim.uid}__${eqKey}`, map.id);
    occupiedVehKeysByOwner.set(`${claim.uid}__${vehKey}`, map.id);
    effectiveMappingOwner.set(map.id, claim.uid);
    executionPlan.equipmentVehicles.push({
      id: map.id,
      ownerUid: claim.uid,
      equipmentNumber: map.equipmentNumber,
      equipmentKey: eqKey,
      vehicleNumber: map.vehicleNumber,
      vehicleKey: vehKey,
    });
    records.push({
      id: map.id,
      collection: 'equipmentVehicles',
      label,
      bucket: 'confident',
      proposedOwnerUid: claim.uid,
      proposedOwnerEmail: claim.email,
      reason: `Verified createdBy UID (${claim.email})`,
    });
  }

  const employeesById = new Map(input.employees.map((e) => [e.id, e]));
  const materialsById = new Map(input.materials.map((m) => [m.id, m]));
  const mappingsById = new Map(input.mappings.map((m) => [m.id, m]));

  // Material Issues
  for (const issue of input.materialIssues) {
    const label = `${issue.transactionDate} · ${issue.materialCode} → ${issue.employeeCode} (${issue.quantity} ${issue.uom})`;
    if (issue.ownerUid) {
      records.push({
        id: issue.id,
        collection: 'materialIssues',
        label,
        bucket: 'alreadyScoped',
        proposedOwnerUid: issue.ownerUid,
        proposedOwnerEmail: usersByUid.get(issue.ownerUid)?.email,
        reason: 'Already has ownerUid',
      });
      continue;
    }

    const claim = verifyUserClaim(issue.issuedByUid, issue.issuedByEmail, usersByUid);
    if (!claim.ok) {
      records.push({
        id: issue.id,
        collection: 'materialIssues',
        label,
        bucket: claim.bucket,
        reason: claim.reason,
      });
      continue;
    }

    const parentEmpExists = employeesById.has(issue.employeeId);
    const parentEmpOwner = effectiveEmployeeOwner.get(issue.employeeId);
    const parentMatExists = materialsById.has(issue.materialId);
    const parentMatOwner = effectiveMaterialOwner.get(issue.materialId);

    if (parentEmpExists && !parentEmpOwner) {
      records.push({
        id: issue.id,
        collection: 'materialIssues',
        label,
        bucket: 'conflicting',
        reason: `Linked employee "${issue.employeeId}" ownership could not be verified`,
      });
      continue;
    }
    if (parentMatExists && !parentMatOwner) {
      records.push({
        id: issue.id,
        collection: 'materialIssues',
        label,
        bucket: 'conflicting',
        reason: `Linked material "${issue.materialId}" ownership could not be verified`,
      });
      continue;
    }
    if (parentEmpOwner && parentEmpOwner !== claim.uid) {
      records.push({
        id: issue.id,
        collection: 'materialIssues',
        label,
        bucket: 'conflicting',
        reason: `issuedByUid (${claim.email}) differs from linked employee owner (${usersByUid.get(parentEmpOwner)?.email || parentEmpOwner})`,
      });
      continue;
    }
    if (parentMatOwner && parentMatOwner !== claim.uid) {
      records.push({
        id: issue.id,
        collection: 'materialIssues',
        label,
        bucket: 'conflicting',
        reason: `issuedByUid (${claim.email}) differs from linked material owner (${usersByUid.get(parentMatOwner)?.email || parentMatOwner})`,
      });
      continue;
    }

    executionPlan.materialIssues.push({ id: issue.id, ownerUid: claim.uid });
    records.push({
      id: issue.id,
      collection: 'materialIssues',
      label,
      bucket: 'confident',
      proposedOwnerUid: claim.uid,
      proposedOwnerEmail: claim.email,
      reason: `Verified issuedByUid/email (${claim.email}) & consistent parent links`,
    });
  }

  // Stock Movements
  for (const mov of input.stockMovements) {
    const label = `${mov.transactionDate} · ${mov.materialCode} (${mov.movementType} ${mov.quantityDelta >= 0 ? `+${mov.quantityDelta}` : mov.quantityDelta} ${mov.uom})`;
    if (mov.ownerUid) {
      records.push({
        id: mov.id,
        collection: 'stockMovements',
        label,
        bucket: 'alreadyScoped',
        proposedOwnerUid: mov.ownerUid,
        proposedOwnerEmail: usersByUid.get(mov.ownerUid)?.email,
        reason: 'Already has ownerUid',
      });
      continue;
    }

    const claim = verifyUserClaim(mov.performedByUid, mov.performedByEmail, usersByUid);
    if (!claim.ok) {
      records.push({
        id: mov.id,
        collection: 'stockMovements',
        label,
        bucket: claim.bucket,
        reason: claim.reason,
      });
      continue;
    }

    const parentMatExists = materialsById.has(mov.materialId);
    const parentMatOwner = effectiveMaterialOwner.get(mov.materialId);
    if (parentMatExists && !parentMatOwner) {
      records.push({
        id: mov.id,
        collection: 'stockMovements',
        label,
        bucket: 'conflicting',
        reason: `Linked material "${mov.materialId}" ownership could not be verified`,
      });
      continue;
    }
    if (parentMatOwner && parentMatOwner !== claim.uid) {
      records.push({
        id: mov.id,
        collection: 'stockMovements',
        label,
        bucket: 'conflicting',
        reason: `performedByUid (${claim.email}) differs from linked material owner (${usersByUid.get(parentMatOwner)?.email || parentMatOwner})`,
      });
      continue;
    }

    executionPlan.stockMovements.push({ id: mov.id, ownerUid: claim.uid });
    records.push({
      id: mov.id,
      collection: 'stockMovements',
      label,
      bucket: 'confident',
      proposedOwnerUid: claim.uid,
      proposedOwnerEmail: claim.email,
      reason: `Verified performedByUid/email (${claim.email})`,
    });
  }

  // Diesel Stock Entries & Diesel Issues (also track involved UIDs for dieselLedger/main analysis)
  const dieselActors = new Set<string>();
  let hasUnverifiedDieselTx = false;

  for (const entry of input.dieselStockEntries) {
    const label = `${entry.transactionDate} · ${entry.entryType} (${entry.quantity} L)`;
    if (entry.ownerUid) {
      dieselActors.add(entry.ownerUid);
      records.push({
        id: entry.id,
        collection: 'dieselStockEntries',
        label,
        bucket: 'alreadyScoped',
        proposedOwnerUid: entry.ownerUid,
        proposedOwnerEmail: usersByUid.get(entry.ownerUid)?.email,
        reason: 'Already has ownerUid',
      });
      continue;
    }

    const claim = verifyUserClaim(entry.performedByUid, entry.performedByEmail, usersByUid);
    if (!claim.ok) {
      hasUnverifiedDieselTx = true;
      records.push({
        id: entry.id,
        collection: 'dieselStockEntries',
        label,
        bucket: claim.bucket,
        reason: claim.reason,
      });
      continue;
    }

    dieselActors.add(claim.uid);
    executionPlan.dieselStockEntries.push({ id: entry.id, ownerUid: claim.uid });
    records.push({
      id: entry.id,
      collection: 'dieselStockEntries',
      label,
      bucket: 'confident',
      proposedOwnerUid: claim.uid,
      proposedOwnerEmail: claim.email,
      reason: `Verified performedByUid/email (${claim.email})`,
    });
  }

  for (const issue of input.dieselIssues) {
    const label = `${issue.transactionDate} · ${issue.equipmentNumber} / ${issue.vehicleNumber} (${issue.quantity} L)`;
    if (issue.ownerUid) {
      dieselActors.add(issue.ownerUid);
      records.push({
        id: issue.id,
        collection: 'dieselIssues',
        label,
        bucket: 'alreadyScoped',
        proposedOwnerUid: issue.ownerUid,
        proposedOwnerEmail: usersByUid.get(issue.ownerUid)?.email,
        reason: 'Already has ownerUid',
      });
      continue;
    }

    const claim = verifyUserClaim(issue.issuedByUid, issue.issuedByEmail, usersByUid);
    if (!claim.ok) {
      hasUnverifiedDieselTx = true;
      records.push({
        id: issue.id,
        collection: 'dieselIssues',
        label,
        bucket: claim.bucket,
        reason: claim.reason,
      });
      continue;
    }

    const parentMapExists = mappingsById.has(issue.mappingId);
    const parentMapOwner = effectiveMappingOwner.get(issue.mappingId);
    if (parentMapExists && !parentMapOwner) {
      hasUnverifiedDieselTx = true;
      records.push({
        id: issue.id,
        collection: 'dieselIssues',
        label,
        bucket: 'conflicting',
        reason: `Linked Equipment-Vehicle "${issue.mappingId}" ownership could not be verified`,
      });
      continue;
    }
    if (parentMapOwner && parentMapOwner !== claim.uid) {
      hasUnverifiedDieselTx = true;
      records.push({
        id: issue.id,
        collection: 'dieselIssues',
        label,
        bucket: 'conflicting',
        reason: `issuedByUid (${claim.email}) differs from mapping owner (${usersByUid.get(parentMapOwner)?.email || parentMapOwner})`,
      });
      continue;
    }

    dieselActors.add(claim.uid);
    executionPlan.dieselIssues.push({ id: issue.id, ownerUid: claim.uid });
    records.push({
      id: issue.id,
      collection: 'dieselIssues',
      label,
      bucket: 'confident',
      proposedOwnerUid: claim.uid,
      proposedOwnerEmail: claim.email,
      reason: `Verified issuedByUid/email (${claim.email}) & mapping link`,
    });
  }

  // Diesel Ledger docs (including legacy dieselLedger/main)
  const scopedLedgers = input.dieselLedgers.filter(
    (l) => l.id !== 'main' && Boolean(l.ownerUid)
  );
  for (const sl of scopedLedgers) {
    records.push({
      id: sl.id || sl.ownerUid || 'scoped',
      collection: 'dieselLedger',
      label: `Tank Balance (${sl.availableBalance} L)`,
      bucket: 'alreadyScoped',
      proposedOwnerUid: sl.ownerUid,
      proposedOwnerEmail: sl.ownerUid ? usersByUid.get(sl.ownerUid)?.email : undefined,
      reason: 'Already scoped dieselLedger/{ownerUid}',
    });
  }

  const mainLedger = input.dieselLedgers.find(
    (l) => l.id === 'main' || !l.ownerUid
  );
  if (mainLedger) {
    const label = `dieselLedger/main (Bal: ${mainLedger.availableBalance} L, Open: ${mainLedger.openingStock} L)`;
    const mainClaim = verifyUserClaim(mainLedger.updatedBy, undefined, usersByUid);

    if (hasUnverifiedDieselTx) {
      records.push({
        id: 'main',
        collection: 'dieselLedger',
        label,
        bucket: 'unresolved',
        reason: 'Diesel stock entries or issues have unresolved/conflicting ownership; resolve before assigning dieselLedger/main',
      });
    } else if (dieselActors.size > 1) {
      const actorEmails = Array.from(dieselActors)
        .map((uid) => usersByUid.get(uid)?.email || uid)
        .join(', ');
      records.push({
        id: 'main',
        collection: 'dieselLedger',
        label,
        bucket: 'conflicting',
        reason: `Shared tank has transactions from multiple owners (${actorEmails}); manual reconciliation required`,
      });
    } else if (!mainClaim.ok) {
      records.push({
        id: 'main',
        collection: 'dieselLedger',
        label,
        bucket: mainClaim.bucket,
        reason: `dieselLedger/main updatedBy: ${mainClaim.reason}`,
      });
    } else if (dieselActors.size === 1 && !dieselActors.has(mainClaim.uid)) {
      const txOwnerUid = Array.from(dieselActors)[0];
      records.push({
        id: 'main',
        collection: 'dieselLedger',
        label,
        bucket: 'conflicting',
        reason: `dieselLedger/main updatedBy (${mainClaim.email}) differs from diesel transaction owner (${usersByUid.get(txOwnerUid)?.email || txOwnerUid})`,
      });
    } else {
      const existingTarget = scopedLedgers.find((l) => l.id === mainClaim.uid || l.ownerUid === mainClaim.uid);
      if (existingTarget) {
        records.push({
          id: 'main',
          collection: 'dieselLedger',
          label,
          bucket: 'alreadyScoped',
          proposedOwnerUid: mainClaim.uid,
          proposedOwnerEmail: mainClaim.email,
          reason: `Already additively copied to dieselLedger/${mainClaim.uid} (legacy main preserved)`,
        });
      } else {
        executionPlan.dieselLedgerCopy = { targetOwnerUid: mainClaim.uid };
        records.push({
          id: 'main',
          collection: 'dieselLedger',
          label,
          bucket: 'confident',
          proposedOwnerUid: mainClaim.uid,
          proposedOwnerEmail: mainClaim.email,
          reason: `Additive copy to dieselLedger/${mainClaim.uid} (${mainClaim.email}); preserves legacy main & exact balances`,
        });
      }
    }
  }

  // Summaries
  const collectionLabels: { collection: MigrationCollectionName; label: string }[] = [
    { collection: 'employees', label: 'Employees' },
    { collection: 'materials', label: 'Materials' },
    { collection: 'equipmentVehicles', label: 'Equipment & Vehicles' },
    { collection: 'materialIssues', label: 'Material Issues' },
    { collection: 'stockMovements', label: 'Stock Movements' },
    { collection: 'dieselStockEntries', label: 'Diesel Stock Entries' },
    { collection: 'dieselIssues', label: 'Diesel Issues' },
    { collection: 'dieselLedger', label: 'Diesel Tank Ledger' },
  ];

  const collectionSummaries: CollectionDryRunSummary[] = collectionLabels.map(({ collection, label }) => {
    const items = records.filter((r) => r.collection === collection);
    return {
      collection,
      label,
      total: items.length,
      alreadyScoped: items.filter((r) => r.bucket === 'alreadyScoped').length,
      confident: items.filter((r) => r.bucket === 'confident').length,
      unresolved: items.filter((r) => r.bucket === 'unresolved').length,
      conflicting: items.filter((r) => r.bucket === 'conflicting').length,
    };
  });

  const ownerMap = new Map<string, OwnerProposedBreakdown>();
  for (const r of records) {
    if (r.bucket !== 'confident' || !r.proposedOwnerUid) continue;
    const profile = usersByUid.get(r.proposedOwnerUid);
    const entry = ownerMap.get(r.proposedOwnerUid) || {
      ownerUid: r.proposedOwnerUid,
      email: profile?.email || r.proposedOwnerEmail || 'unknown',
      displayName: profile?.displayName || r.proposedOwnerUid,
      totalRecords: 0,
      byCollection: {},
    };
    entry.totalRecords += 1;
    entry.byCollection[r.collection] = (entry.byCollection[r.collection] || 0) + 1;
    ownerMap.set(r.proposedOwnerUid, entry);
  }

  return {
    generatedAt: new Date().toISOString(),
    totals: {
      total: records.length,
      alreadyScoped: records.filter((r) => r.bucket === 'alreadyScoped').length,
      confident: records.filter((r) => r.bucket === 'confident').length,
      unresolved: records.filter((r) => r.bucket === 'unresolved').length,
      conflicting: records.filter((r) => r.bucket === 'conflicting').length,
    },
    collectionSummaries,
    proposedOwners: Array.from(ownerMap.values()).sort(
      (a, b) => b.totalRecords - a.totalRecords
    ),
    records,
    executionPlan,
  };
}
