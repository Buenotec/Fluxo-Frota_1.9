import { initializeApp } from 'firebase/app';
import { getAuth, GoogleAuthProvider, signInWithPopup, signInWithRedirect, signOut, onAuthStateChanged } from 'firebase/auth';
import { 
  getFirestore, 
  doc, 
  getDoc as originalGetDoc, 
  setDoc as originalSetDoc, 
  onSnapshot as originalOnSnapshot, 
  collection, 
  query, 
  getDocs as originalGetDocs, 
  updateDoc as originalUpdateDoc, 
  deleteDoc as originalDeleteDoc, 
  serverTimestamp 
} from 'firebase/firestore';
import firebaseConfig from '../../firebase-applet-config.json';

// Detect Netlify production deployment or other external hosted environments
const isExternalDeploy = 
  typeof window !== 'undefined' && 
  (window.location.hostname.includes('netlify.app') || 
   window.location.hostname.includes('fluxo-frota-oficial') ||
   (!window.location.hostname.includes('run.app') && 
    !window.location.hostname.includes('localhost') && 
    !window.location.hostname.includes('127.0.0.1')));

// Use official user Firebase credentials on production external deployments
const configToUse = isExternalDeploy ? {
  apiKey: "AIzaSyAjjKZYAmy8SfLu3Ahb37GawNf4BvwYpdo",
  authDomain: "fluxo-frota-oficial.firebaseapp.com",
  projectId: "fluxo-frota-oficial",
  storageBucket: "fluxo-frota-oficial.firebasestorage.app",
  messagingSenderId: "675272405968",
  appId: "1:675272405968:web:6b3cf740f4e6c4f03a7fd5",
  measurementId: "G-LVQLZYDG4Y",
  firestoreDatabaseId: "(default)"
} : firebaseConfig;

const app = initializeApp(configToUse);
export const auth = getAuth(app);
export const db = getFirestore(app, configToUse.firestoreDatabaseId === "(default)" ? undefined : (configToUse as any).firestoreDatabaseId);

export const googleProvider = new GoogleAuthProvider();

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
  }
}

export function handleFirestoreError(error: unknown, operationType: OperationType, path: string | null): never {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid || null,
      email: auth.currentUser?.email || null,
      emailVerified: auth.currentUser?.emailVerified || null,
      isAnonymous: auth.currentUser?.isAnonymous || null,
      tenantId: auth.currentUser?.tenantId || null,
      providerInfo: auth.currentUser?.providerData?.map(provider => ({
        providerId: provider.providerId,
        email: provider.email,
      })) || []
    },
    operationType,
    path
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

export async function getDoc(reference: any) {
  try {
    return await originalGetDoc(reference);
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, reference.path || null);
  }
}

export async function getDocs(queryRef: any) {
  try {
    return await originalGetDocs(queryRef);
  } catch (error) {
    const path = queryRef.path || (queryRef.query ? queryRef.query.path : null) || null;
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export async function setDoc(reference: any, data: any, options?: any) {
  try {
    return await originalSetDoc(reference, data, options);
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, reference.path || null);
  }
}

export async function updateDoc(reference: any, ...args: any[]) {
  try {
    return await (originalUpdateDoc as any)(reference, ...args);
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, reference.path || null);
  }
}

export async function deleteDoc(reference: any) {
  try {
    return await originalDeleteDoc(reference);
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, reference.path || null);
  }
}

export function onSnapshot(reference: any, ...args: any[]) {
  const path = reference.path || (reference.ref ? reference.ref.path : null) || null;
  
  if (typeof args[0] === 'function') {
    const onNext = args[0];
    const onError = args[1];
    const wrappedOnError = (error: any) => {
      try {
        handleFirestoreError(error, OperationType.GET, path);
      } catch (e) {
        if (onError) {
          onError(e);
        } else {
          throw e;
        }
      }
    };
    return originalOnSnapshot(reference, onNext, wrappedOnError);
  } else if (typeof args[0] === 'object' && typeof args[1] === 'function') {
    const secondArg = args[1];
    if (typeof secondArg === 'function') {
      const options = args[0];
      const onNext = args[1];
      const onError = args[2];
      const wrappedOnError = (error: any) => {
        try {
          handleFirestoreError(error, OperationType.GET, path);
        } catch (e) {
          if (onError) {
            onError(e);
          } else {
            throw e;
          }
        }
      };
      return originalOnSnapshot(reference, options, onNext, wrappedOnError);
    }
  }
  
  let observer = args[0];
  let options = undefined;
  if (args[1] !== undefined) {
    options = args[0];
    observer = args[1];
  }
  
  if (observer && typeof observer === 'object') {
    const originalError = observer.error;
    const wrappedObserver = {
      ...observer,
      error: (error: any) => {
        try {
          handleFirestoreError(error, OperationType.GET, path);
        } catch (e) {
          if (originalError) {
            originalError(e);
          } else {
            throw e;
          }
        }
      }
    };
    if (options) {
      return originalOnSnapshot(reference, options, wrappedObserver);
    } else {
      return originalOnSnapshot(reference, wrappedObserver);
    }
  }
  
  return (originalOnSnapshot as any)(reference, ...args);
}

export { 
  signInWithPopup, 
  signInWithRedirect,
  signOut, 
  onAuthStateChanged,
  doc,
  collection,
  query,
  serverTimestamp
};
