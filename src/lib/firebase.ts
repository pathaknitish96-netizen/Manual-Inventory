import { initializeApp, type FirebaseApp } from 'firebase/app';
import { getAuth, GoogleAuthProvider, type Auth } from 'firebase/auth';
import {
  doc,
  getDocFromServer,
  getFirestore,
  initializeFirestore,
  type Firestore,
} from 'firebase/firestore';
import firebaseConfig from '../../firebase-applet-config.json';

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  code?: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

export const isFirebaseConfigured = Boolean(
  firebaseConfig &&
    firebaseConfig.apiKey &&
    firebaseConfig.projectId &&
    firebaseConfig.projectId !== 'remixed-project-id' &&
    firebaseConfig.firestoreDatabaseId
);

let app: FirebaseApp;
let dbInstance: Firestore;
let authInstance: Auth;

if (isFirebaseConfigured) {
  app = initializeApp(firebaseConfig);
  try {
    dbInstance = initializeFirestore(
      app,
      { experimentalAutoDetectLongPolling: true },
      firebaseConfig.firestoreDatabaseId
    );
  } catch {
    dbInstance = getFirestore(app, firebaseConfig.firestoreDatabaseId);
  }
  authInstance = getAuth(app);
} else {
  app = initializeApp({ apiKey: 'unconfigured', projectId: 'unconfigured', appId: 'unconfigured' });
  dbInstance = getFirestore(app);
  authInstance = getAuth(app);
}

export const db = dbInstance;
export const auth = authInstance;
export const googleProvider = new GoogleAuthProvider();
googleProvider.setCustomParameters({ prompt: 'select_account' });

function extractFirebaseErrorCode(error: unknown): string {
  if (
    error &&
    typeof error === 'object' &&
    'code' in error &&
    typeof (error as { code?: unknown }).code === 'string'
  ) {
    return (error as { code: string }).code;
  }
  return '';
}

export function buildFirestoreErrorInfo(
  error: unknown,
  operationType: OperationType,
  path: string | null
): FirestoreErrorInfo {
  const code = extractFirebaseErrorCode(error);
  return {
    error: error instanceof Error ? error.message : String(error),
    ...(code ? { code } : {}),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo:
        auth.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email,
        })) || [],
    },
    operationType,
    path,
  };
}

export function formatFirestoreError(error: unknown): string {
  const raw = error instanceof Error ? error.message : String(error || 'Unknown database error');
  const directCode = extractFirebaseErrorCode(error);
  try {
    const parsed = JSON.parse(raw) as Partial<FirestoreErrorInfo>;
    if (parsed && typeof parsed.error === 'string') {
      const code = parsed.code || directCode || '';
      const pathLabel = parsed.path || 'Firestore';
      if (
        code === 'permission-denied' ||
        parsed.error.toLowerCase().includes('missing or insufficient permissions')
      ) {
        return `Permission denied on ${pathLabel} (${code || 'permission-denied'}): verify user role approval, ownerUid scope, and deployed Firestore security rules.`;
      }
      if (code === 'unavailable' || parsed.error.toLowerCase().includes('offline')) {
        return `Firestore is temporarily unreachable (${pathLabel}, ${code || 'unavailable'}). Check internet connection and retry.`;
      }
      if (code === 'failed-precondition') {
        return `Firestore query precondition failed on ${pathLabel} (${code}): ${parsed.error}`;
      }
      const codeTag = code ? ` [${code}]` : '';
      return `${parsed.error} (${pathLabel}${codeTag})`;
    }
  } catch {
    // Raw message is already plain text
  }
  return directCode && !raw.includes(directCode) ? `[${directCode}] ${raw}` : raw;
}

export function recordFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): { info: FirestoreErrorInfo; message: string; code: string } {
  const info = buildFirestoreErrorInfo(error, operationType, path);
  console.error('Firestore Error: ', JSON.stringify(info));
  return {
    info,
    message: formatFirestoreError(JSON.stringify(info)),
    code: info.code || '',
  };
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  const errInfo = buildFirestoreErrorInfo(error, operationType, path);
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

export async function testConnection(): Promise<{ ok: boolean; offline: boolean }> {
  if (!isFirebaseConfigured) {
    return { ok: false, offline: false };
  }
  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
    return { ok: true, offline: false };
  } catch (error) {
    const msg = error instanceof Error ? error.message.toLowerCase() : '';
    const code = extractFirebaseErrorCode(error);
    if (
      code === 'unavailable' ||
      msg.includes('the client is offline') ||
      msg.includes('client is offline') ||
      msg.includes('network error')
    ) {
      console.error('Firestore connection check reported offline state:', msg || code);
      return { ok: false, offline: true };
    }
    return { ok: true, offline: false };
  }
}

export const BOOTSTRAPPED_ADMIN_EMAIL = 'pathaknitish96@gmail.com';
export const firebaseProjectMeta = {
  projectId: firebaseConfig?.projectId || '',
  firestoreDatabaseId: firebaseConfig?.firestoreDatabaseId || '',
};
