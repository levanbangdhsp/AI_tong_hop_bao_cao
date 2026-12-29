import { initializeApp } from 'firebase/app';
import {
  GoogleAuthProvider,
  browserLocalPersistence,
  browserPopupRedirectResolver,
  browserSessionPersistence,
  getAuth,
  indexedDBLocalPersistence,
  initializeAuth,
  onAuthStateChanged,
  signInWithPopup,
  signOut,
  type Auth,
  type User,
} from 'firebase/auth';
import {
  getFirestore,
} from 'firebase/firestore';
import firebaseConfig from '../firebase-applet-config.json';

const FIRESTORE_DATABASE_ID =
  (firebaseConfig as { firestoreDatabaseId?: string }).firestoreDatabaseId ||
  'ai-studio-tnghpbocoshhsptp-b7714512-284e-496c-84b0-580ba1307d16';

const app = initializeApp(firebaseConfig);
export const db = getFirestore(app, FIRESTORE_DATABASE_ID);

function createPersistentAuth(): Auth {
  try {
    return initializeAuth(app, {
      persistence: [
        indexedDBLocalPersistence,
        browserLocalPersistence,
        browserSessionPersistence,
      ],
      popupRedirectResolver: browserPopupRedirectResolver,
    });
  } catch {
    return getAuth(app);
  }
}

export const auth = createPersistentAuth();

export const SCOPES = [
  'https://www.googleapis.com/auth/forms.body.readonly',
  'https://www.googleapis.com/auth/forms.responses.readonly',
  'https://www.googleapis.com/auth/spreadsheets.readonly',
] as const;

export const googleProvider = new GoogleAuthProvider();
for (const scope of SCOPES) {
  googleProvider.addScope(scope);
}
googleProvider.setCustomParameters({ prompt: 'select_account' });

// Strictly in-memory OAuth access token cache (never persisted to localStorage/sessionStorage).
let cachedWorkspaceAccessToken: string | null = null;
let cachedWorkspaceUserEmail: string | null = null;

onAuthStateChanged(auth, (user) => {
  if (!user) {
    cachedWorkspaceAccessToken = null;
    cachedWorkspaceUserEmail = null;
  }
});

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

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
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
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}


export async function signInWithGoogleAccount() {
  const result = await signInWithPopup(auth, googleProvider);
  const credential = GoogleAuthProvider.credentialFromResult(result);
  if (credential?.accessToken) {
    cachedWorkspaceAccessToken = credential.accessToken;
    cachedWorkspaceUserEmail = result.user.email ?? null;
  }
  return result;
}

export async function connectGoogleFormsAccount(): Promise<{
  user: User;
  accessToken: string;
}> {
  const formsProvider = new GoogleAuthProvider();
  for (const scope of SCOPES) {
    formsProvider.addScope(scope);
  }
  formsProvider.setCustomParameters({ prompt: 'consent select_account' });
  const result = await signInWithPopup(auth, formsProvider);
  const credential = GoogleAuthProvider.credentialFromResult(result);
  if (!credential?.accessToken) {
    throw new Error('Không lấy được quyền truy cập Google Forms từ cửa sổ đăng nhập Google.');
  }
  cachedWorkspaceAccessToken = credential.accessToken;
  cachedWorkspaceUserEmail = result.user.email ?? null;
  return { user: result.user, accessToken: credential.accessToken };
}

export async function connectGoogleSheetsAccount(): Promise<{
  user: User;
  accessToken: string;
}> {
  const sheetsProvider = new GoogleAuthProvider();
  for (const scope of SCOPES) {
    sheetsProvider.addScope(scope);
  }
  sheetsProvider.setCustomParameters({ prompt: 'consent select_account' });
  const result = await signInWithPopup(auth, sheetsProvider);
  const credential = GoogleAuthProvider.credentialFromResult(result);
  if (!credential?.accessToken) {
    throw new Error('Không lấy được quyền chỉ-đọc Google Sheets từ cửa sổ đăng nhập Google.');
  }
  cachedWorkspaceAccessToken = credential.accessToken;
  cachedWorkspaceUserEmail = result.user.email ?? null;
  return { user: result.user, accessToken: credential.accessToken };
}

export function getGoogleFormsAccessToken(): string | null {
  return cachedWorkspaceAccessToken;
}

export function getGoogleSheetsAccessToken(): string | null {
  return cachedWorkspaceAccessToken;
}

export function getGoogleFormsUserEmail(): string | null {
  return cachedWorkspaceUserEmail || auth.currentUser?.email || null;
}

export function clearGoogleFormsAccessToken(): void {
  cachedWorkspaceAccessToken = null;
  cachedWorkspaceUserEmail = null;
}

export async function signOutGoogleAccount() {
  clearGoogleFormsAccessToken();
  return signOut(auth);
}
