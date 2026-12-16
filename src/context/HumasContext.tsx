import React, { createContext, useCallback, useContext, useEffect, useMemo, useRef, useState } from 'react';
import {
  User,
  createUserWithEmailAndPassword,
  getRedirectResult,
  onAuthStateChanged,
  sendEmailVerification,
  sendPasswordResetEmail,
  signInWithEmailAndPassword,
  signOut,
  updateProfile,
} from 'firebase/auth';
import {
  addDoc,
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  limit,
  onSnapshot,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  writeBatch,
} from 'firebase/firestore';
import {
  FirestoreHealthResult,
  OperationType,
  PRIMARY_ADMIN_EMAIL,
  activeFirebaseConfig,
  auth,
  checkFirestoreHealth,
  clearWorkspaceAccessToken,
  db,
  getSecondaryAuth,
  getWorkspaceAccessToken,
  handleFirestoreError,
  signInWithGoogleBasic,
  signInWithGoogleWorkspace,
} from '../firebase';
import {
  ActivityGallery,
  AdminCredential,
  InquiryStatus,
  MouPartner,
  PartnershipInquiry,
  PublicationProof,
  RoleInvite,
  RoleRequest,
  StaffAccount,
  StaffRole,
} from '../types/humas';
import {
  INITIAL_ACTIVITY_GALLERY,
  INITIAL_INQUIRIES,
  INITIAL_MOU_PARTNERS,
  INITIAL_PUBLICATION_PROOFS,
} from '../data/seedData';
import {
  DriveFileFolder,
  DriveUploadResult,
  GasAuthContext,
  GasAuthStatusInfo,
  SpreadsheetStaffLists,
  SpreadsheetStaffRowPayload,
  SpreadsheetSyncResult,
  SpreadsheetUserSession,
  approveSpreadsheetRoleRequest,
  claimPrimaryAdminViaSpreadsheet,
  clearStoredSpreadsheetMeta,
  deleteDriveFile,
  deleteSpreadsheetStaffUser,
  fetchGasAuthStatus,
  fetchSpreadsheetStaffUsers,
  getStoredSpreadsheetMeta,
  isGasConfigured,
  loginViaSpreadsheet,
  logoutViaSpreadsheet,
  purgeLegacyAccountStorage,
  readAllFromSpreadsheet,
  registerViaSpreadsheet,
  rejectSpreadsheetRoleRequest,
  saveStoredSpreadsheetMeta,
  setCustomGasWebAppUrl,
  syncAllToSpreadsheet,
  syncRecordToSpreadsheet,
  syncStaffSheetToSpreadsheet,
  updateSpreadsheetStaffUser,
  uploadFileToDrive,
  upsertSpreadsheetStaffUser,
} from '../utils/driveUploader';
import {
  WorkspaceAuthError,
  createHumasSpreadsheet,
  syncAllToNativeSpreadsheet,
} from '../utils/googleWorkspace';

export interface PortalUser {
  uid: string;
  email: string | null;
  displayName: string | null;
  photoURL: string | null;
  emailVerified: boolean;
  providerData?: Array<{ providerId?: string | null; email?: string | null }>;
}

interface HumasContextValue {
  // Theme
  isDark: boolean;
  toggleDark: () => void;

  // Auth & RBAC
  user: PortalUser | null;
  authSource: 'firebase' | 'spreadsheet' | null;
  authReady: boolean;
  staffRole: StaffRole | null;
  isPrimaryAdmin: boolean;
  isAdmin: boolean;
  isAuthorizedStaff: boolean;
  isAccountDisabled: boolean;
  needsVerification: boolean;
  myRoleRequest: RoleRequest | null;
  sessionNotice: string;
  clearSessionNotice: () => void;
  hasWorkspaceToken: boolean;
  connectGoogleWorkspace: () => Promise<boolean>;
  gasAuthStatus: GasAuthStatusInfo;
  refreshGasAuthStatus: () => Promise<GasAuthStatusInfo>;
  resetCustomGasBridge: () => void;
  sheetRefreshing: boolean;
  lastSheetRefreshAt: string;
  refreshSpreadsheetNow: () => Promise<boolean>;
  loginWithEmail: (email: string, password: string) => Promise<boolean>;
  registerWithEmail: (name: string, email: string, password: string) => Promise<void>;
  loginWithGoogle: (loginHint?: string) => Promise<boolean>;
  loginWithSpreadsheet: (email: string, password: string) => Promise<boolean>;
  claimPrimaryAdminSpreadsheet: (password: string, name?: string) => Promise<boolean>;
  registerWithSpreadsheet: (name: string, email: string, password: string) => Promise<string>;
  resendVerification: () => Promise<void>;
  refreshUserStatus: () => Promise<boolean>;
  requestPasswordReset: (email: string) => Promise<void>;
  logout: () => Promise<void>;
  submitRoleRequest: (name: string, requestedNote: string) => Promise<void>;

  // Public & Staff Data
  mouList: MouPartner[];
  galleryList: ActivityGallery[];
  publicationList: PublicationProof[];
  inquiryList: PartnershipInquiry[];
  usingFallbackMou: boolean;
  usingFallbackGallery: boolean;
  usingFallbackPublications: boolean;
  loadingData: boolean;
  useSpreadsheetDb: boolean;
  firestoreConnected: boolean;
  firestoreHealth: FirestoreHealthResult;
  firestoreIssue: string;

  // Admin Role Management Data
  staffAccounts: StaffAccount[];
  adminCredentials: Record<string, AdminCredential>;
  roleInvites: RoleInvite[];
  roleRequests: RoleRequest[];

  // Drive Upload Helper (forwards active Firebase or Spreadsheet auth)
  uploadAssetToDrive: (
    file: File,
    folder: DriveFileFolder,
    onProgress?: (percent: number, label: string) => void
  ) => Promise<DriveUploadResult>;

  // Content Mutations (Admin & HUMAS)
  saveMouPartner: (
    data: Omit<MouPartner, 'id' | 'createdAt' | 'updatedAt' | 'createdBy'>,
    existingId?: string
  ) => Promise<void>;
  removeMouPartner: (partner: MouPartner) => Promise<void>;

  addActivityGallery: (
    data: Omit<ActivityGallery, 'id' | 'createdAt' | 'updatedAt' | 'createdBy'>
  ) => Promise<void>;
  removeActivityGallery: (item: ActivityGallery) => Promise<void>;

  addPublicationProof: (
    data: Omit<PublicationProof, 'id' | 'createdAt' | 'updatedAt' | 'createdBy'>
  ) => Promise<void>;
  removePublicationProof: (item: PublicationProof) => Promise<void>;

  submitPartnershipInquiry: (
    data: Omit<PartnershipInquiry, 'id' | 'status' | 'createdAt' | 'updatedAt'>
  ) => Promise<void>;
  updateInquiryStatus: (id: string, status: InquiryStatus) => Promise<void>;
  removeInquiry: (id: string) => Promise<void>;

  // Role & User Management Mutations (Strict Admin Only)
  createStaffUserByAdmin: (
    name: string,
    email: string,
    password: string,
    role: StaffRole
  ) => Promise<{
    uid: string;
    mode: 'created_auth' | 'invited_google' | 'linked_existing' | 'invited_existing';
  }>;
  inviteStaffByEmail: (email: string, name: string, role: StaffRole) => Promise<void>;
  assignStaffByUid: (
    uid: string,
    email: string,
    name: string,
    role: StaffRole,
    initialPassword?: string
  ) => Promise<void>;
  assignStaffAuto: (params: {
    email: string;
    name: string;
    role: StaffRole;
    uid?: string;
    password?: string;
  }) => Promise<{ mode: 'uid_linked' | 'created_auth' | 'invited_auto_bind'; uid?: string }>;
  updateStaffAccount: (
    uid: string,
    updates: { name: string; role: StaffRole; isActive: boolean }
  ) => Promise<void>;
  updateStaffCredential: (uid: string, email: string, initialPassword: string) => Promise<void>;
  deleteStaffCredential: (uid: string) => Promise<void>;
  removeStaffAccount: (uid: string, email?: string) => Promise<void>;
  updateRoleInvite: (email: string, name: string, role: StaffRole) => Promise<void>;
  revokeRoleInvite: (email: string) => Promise<void>;
  approveRoleRequest: (request: RoleRequest, role: StaffRole) => Promise<void>;
  rejectRoleRequest: (uid: string) => Promise<void>;
  deleteRoleRequest: (uid: string) => Promise<void>;

  seedSampleDataToFirestore: () => Promise<number>;
  cleanupFirebaseForeignData: (options: {
    removeForeignStaff: boolean;
    resetSpreadsheetBinding: boolean;
    clearLocalCache: boolean;
    clearPortalContent?: boolean;
  }) => Promise<{
    removedStaff: number;
    removedInvites: number;
    removedRequests: number;
    removedContent: number;
    resetSpreadsheet: boolean;
    clearedStorage: boolean;
  }>;

  // Google Spreadsheet Database Sync & Rekap
  spreadsheetId: string;
  spreadsheetUrl: string;
  spreadsheetTitle: string;
  spreadsheetOwnerEmail: string;
  foreignSpreadsheetDetected: boolean;
  lastSheetSyncAt: string;
  sheetSyncing: boolean;
  createNewSpreadsheetWithGoogle: (customTitle?: string) => Promise<SpreadsheetSyncResult>;
  syncDatabaseToSpreadsheet: (options?: {
    createNew?: boolean;
    title?: string;
  }) => Promise<SpreadsheetSyncResult>;
  syncAllStaffToSpreadsheet: () => Promise<boolean>;
}

const HumasContext = createContext<HumasContextValue | null>(null);

export const HumasProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  // Theme
  const [isDark, setIsDark] = useState<boolean>(() => {
    if (typeof window === 'undefined') return false;
    return window.localStorage.getItem('humasloka_theme') === 'dark';
  });

  useEffect(() => {
    const root = document.documentElement;
    if (isDark) {
      root.classList.add('dark');
      window.localStorage.setItem('humasloka_theme', 'dark');
    } else {
      root.classList.remove('dark');
      window.localStorage.setItem('humasloka_theme', 'light');
    }
  }, [isDark]);

  const toggleDark = () => setIsDark((prev) => !prev);

  // Firebase Auth & RBAC state
  const [firebaseUser, setFirebaseUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [roleReady, setRoleReady] = useState(false);
  const [firebaseStaffRole, setFirebaseStaffRole] = useState<StaffRole | null>(null);
  const [isAccountDisabled, setIsAccountDisabled] = useState(false);
  const [myRoleRequest, setMyRoleRequest] = useState<RoleRequest | null>(null);
  const [firestoreConnected, setFirestoreConnected] = useState(true);
  const [firestoreHealth, setFirestoreHealth] = useState<FirestoreHealthResult>({ connected: true });
  const [firestoreIssue, setFirestoreIssue] = useState('');
  const [listenerError, setListenerError] = useState<Error | null>(null);
  const [, setUserRevision] = useState(0);
  const bootstrapInFlightRef = useRef<Record<string, Promise<boolean>>>({});
  const resolveRoleInFlightRef = useRef<Record<string, Promise<boolean>>>({});

  // Spreadsheet Auth state (session token strictly held in React memory / ref, never persisted in web storage)
  const [sheetUser, setSheetUser] = useState<SpreadsheetUserSession | null>(null);
  const [sheetSessionToken, setSheetSessionToken] = useState<string>('');
  const sheetSessionTokenRef = useRef<string>('');
  const [sessionNotice, setSessionNotice] = useState<string>('');
  const clearSessionNotice = useCallback(() => setSessionNotice(''), []);
  const [sheetRefreshing, setSheetRefreshing] = useState(false);
  const [lastSheetRefreshAt, setLastSheetRefreshAt] = useState('');
  const lastSheetFetchAtRef = useRef<number>(0);
  const sheetRefreshPromiseRef = useRef<Promise<boolean> | null>(null);
  const [hasWorkspaceToken, setHasWorkspaceToken] = useState<boolean>(() => {
    purgeLegacyAccountStorage();
    return Boolean(getWorkspaceAccessToken());
  });
  const [gasConfigVersion, setGasConfigVersion] = useState(0);
  const [gasAuthStatus, setGasAuthStatus] = useState<GasAuthStatusInfo>({
    checked: false,
    reachable: false,
    supportsAuth: false,
    primaryAdminClaimed: false,
    spreadsheetUrl: getStoredSpreadsheetMeta()?.spreadsheetUrl || '',
  });

  const reportListenerError = useCallback(
    (error: unknown, operationType: OperationType, path: string | null) => {
      if (!auth.currentUser) return;
      try {
        handleFirestoreError(error, operationType, path);
      } catch (wrapped) {
        setListenerError(wrapped instanceof Error ? wrapped : new Error(String(wrapped)));
      }
    },
    []
  );

  // Google Spreadsheet Sync metadata state
  const [spreadsheetId, setSpreadsheetId] = useState<string>(
    () => getStoredSpreadsheetMeta()?.spreadsheetId || ''
  );
  const [spreadsheetUrl, setSpreadsheetUrl] = useState<string>(
    () => getStoredSpreadsheetMeta()?.spreadsheetUrl || ''
  );
  const [spreadsheetTitle, setSpreadsheetTitle] = useState<string>(
    () => getStoredSpreadsheetMeta()?.spreadsheetTitle || 'HumasLoka_Database_Rekap'
  );
  const [spreadsheetOwnerEmail, setSpreadsheetOwnerEmail] = useState<string>(
    () => getStoredSpreadsheetMeta()?.ownerEmail || ''
  );
  const [lastSheetSyncAt, setLastSheetSyncAt] = useState<string>(
    () => getStoredSpreadsheetMeta()?.lastSyncedAt || ''
  );
  const [sheetSyncing, setSheetSyncing] = useState(false);

  const captureSheetMeta = useCallback(
    (
      meta: {
        spreadsheetId?: string;
        spreadsheetUrl?: string;
        spreadsheetTitle?: string;
        ownerEmail?: string;
        lastSyncedAt?: string;
        syncedAt?: string;
      } | null
    ) => {
      if (!meta) return;
      if (meta.spreadsheetId) setSpreadsheetId(meta.spreadsheetId);
      if (meta.spreadsheetUrl) setSpreadsheetUrl(meta.spreadsheetUrl);
      if (meta.spreadsheetTitle) setSpreadsheetTitle(meta.spreadsheetTitle);
      if (meta.ownerEmail) setSpreadsheetOwnerEmail(meta.ownerEmail.trim().toLowerCase());
      const ts = meta.lastSyncedAt || meta.syncedAt;
      if (ts) setLastSheetSyncAt(ts);
    },
    []
  );

  const refreshGasAuthStatus = useCallback(async (): Promise<GasAuthStatusInfo> => {
    const info = await fetchGasAuthStatus();
    setGasAuthStatus(info);
    if (info.spreadsheetUrl && info.primaryAdminEmail?.toLowerCase() === PRIMARY_ADMIN_EMAIL.toLowerCase()) {
      setSpreadsheetUrl(info.spreadsheetUrl);
    }
    return info;
  }, []);

  const resetCustomGasBridge = useCallback(() => {
    setCustomGasWebAppUrl('');
    setGasConfigVersion((v) => v + 1);
    refreshGasAuthStatus().catch(() => {});
  }, [refreshGasAuthStatus]);

  const getGasAuthContext = useCallback(async (): Promise<GasAuthContext | undefined> => {
    if (sheetSessionTokenRef.current) {
      return { sessionToken: sheetSessionTokenRef.current };
    }
    if (auth.currentUser) {
      try {
        const firebaseIdToken = await auth.currentUser.getIdToken();
        return {
          firebaseIdToken,
          firebaseApiKey: activeFirebaseConfig.apiKey,
        };
      } catch {
        return undefined;
      }
    }
    return undefined;
  }, []);

  useEffect(() => {
    purgeLegacyAccountStorage();
    checkFirestoreHealth().then((health) => {
      setFirestoreHealth(health);
      setFirestoreConnected(health.connected);
      if (!health.connected && health.message) {
        setFirestoreIssue(health.message);
      }
    });
    if (isGasConfigured()) {
      refreshGasAuthStatus().catch(() => {});
    } else {
      setGasAuthStatus({
        checked: true,
        reachable: false,
        supportsAuth: false,
        primaryAdminClaimed: false,
        spreadsheetUrl: getStoredSpreadsheetMeta()?.spreadsheetUrl || '',
      });
    }
  }, [refreshGasAuthStatus]);

  const resolveUserRole = useCallback(async (fbUser: User | null): Promise<boolean> => {
    if (!fbUser) {
      setFirebaseStaffRole(null);
      setIsAccountDisabled(false);
      setMyRoleRequest(null);
      setRoleReady(true);
      return false;
    }

    const existingPromise = resolveRoleInFlightRef.current[fbUser.uid];
    if (existingPromise) {
      return existingPromise;
    }

    const normalizedEmail = (
      fbUser.email ||
      fbUser.providerData?.find((p) => Boolean(p?.email))?.email ||
      ''
    )
      .trim()
      .toLowerCase();

    if (!normalizedEmail) {
      setFirebaseStaffRole(null);
      setIsAccountDisabled(false);
      setMyRoleRequest(null);
      setRoleReady(true);
      return false;
    }

    const task = (async (): Promise<boolean> => {
      try {
        const roleRef = doc(db, 'admins', fbUser.uid);
        let roleSnap: Awaited<ReturnType<typeof getDoc>> | null = null;
        try {
          roleSnap = await getDoc(roleRef);
        } catch (readErr) {
          const readMsg = readErr instanceof Error ? readErr.message : String(readErr);
          if (readMsg.toLowerCase().includes('not-found') || readMsg.toLowerCase().includes('offline')) {
            setFirestoreIssue(
              'Database Firestore belum tersedia atau koneksi sedang offline. Periksa konfigurasi Firebase Anda.'
            );
          }
          roleSnap = null;
        }

        if (roleSnap && roleSnap.exists()) {
          const data = roleSnap.data() as Omit<StaffAccount, 'uid'>;
          const recordEmail = (data.email || '').trim().toLowerCase();
          if (normalizedEmail === PRIMARY_ADMIN_EMAIL && fbUser.emailVerified) {
            if (data.role !== 'admin' || data.isActive !== true) {
              const rawName = (data.name || fbUser.displayName || 'Admin Utama Sekolah').trim().slice(0, 100);
              updateDoc(roleRef, {
                name: rawName.length >= 2 ? rawName : 'Admin Utama Sekolah',
                role: 'admin',
                isActive: true,
                assignedBy: fbUser.uid,
                updatedAt: serverTimestamp(),
              }).catch((err) => console.error('Gagal menyinkronkan role Admin Utama:', err));
            }
            setFirebaseStaffRole('admin');
            setIsAccountDisabled(false);
            setMyRoleRequest(null);
            return true;
          }
          if (recordEmail && recordEmail !== normalizedEmail) {
            setFirebaseStaffRole(null);
            setIsAccountDisabled(false);
            setMyRoleRequest(null);
            return false;
          }
          if (data.isActive === false) {
            setFirebaseStaffRole(null);
            setIsAccountDisabled(true);
            setMyRoleRequest(null);
            return false;
          }
          if (data.role === 'admin' && !fbUser.emailVerified) {
            setFirebaseStaffRole(null);
            setIsAccountDisabled(false);
            setMyRoleRequest(null);
            return false;
          }
          const resolvedRole: StaffRole = data.role === 'admin' ? 'admin' : 'humas';
          setFirebaseStaffRole(resolvedRole);
          setIsAccountDisabled(false);
          setMyRoleRequest(null);
          return true;
        }

        if (!fbUser.emailVerified) {
          setFirebaseStaffRole(null);
          setIsAccountDisabled(false);
          setMyRoleRequest(null);
          return false;
        }

        if (normalizedEmail === PRIMARY_ADMIN_EMAIL) {
          const key = fbUser.uid;
          const rawAdminName = (fbUser.displayName || 'Admin Utama Sekolah').trim().slice(0, 100);
          const safeAdminName = rawAdminName.length >= 2 ? rawAdminName : 'Admin Utama Sekolah';
          if (!bootstrapInFlightRef.current[key]) {
            bootstrapInFlightRef.current[key] = setDoc(roleRef, {
              email: normalizedEmail,
              name: safeAdminName,
              role: 'admin',
              isActive: true,
              assignedBy: fbUser.uid,
              createdAt: serverTimestamp(),
              updatedAt: serverTimestamp(),
            })
              .then(() => {
                setFirestoreIssue('');
                return true;
              })
              .catch((err) => {
                const errMsg = err instanceof Error ? err.message : String(err);
                console.error('Bootstrap Admin Utama gagal:', errMsg);
                if (errMsg.toLowerCase().includes('permission') || errMsg.toLowerCase().includes('insufficient')) {
                  setFirestoreIssue(
                    'Aturan keamanan Firestore (firestore.rules) belum diterapkan pada proyek Firebase ini, sehingga profil Admin Utama belum dapat ditulis.'
                  );
                }
                return false;
              })
              .finally(() => {
                delete bootstrapInFlightRef.current[key];
              });
          }
          await bootstrapInFlightRef.current[key];
          setFirebaseStaffRole('admin');
          setIsAccountDisabled(false);
          setMyRoleRequest(null);
          setRoleReady(true);
          return true;
        }

        if (normalizedEmail) {
          try {
            const inviteRef = doc(db, 'role_invites', normalizedEmail);
            const inviteSnap = await getDoc(inviteRef);
            if (inviteSnap.exists()) {
              const invite = inviteSnap.data() as RoleInvite;
              const rawInviteName = (
                invite.name ||
                fbUser.displayName ||
                normalizedEmail.split('@')[0] ||
                'Staf Sekolah'
              )
                .trim()
                .slice(0, 100);
              const safeInviteName = rawInviteName.length >= 2 ? rawInviteName : 'Staf Sekolah';
              const batch = writeBatch(db);
              batch.set(roleRef, {
                email: normalizedEmail,
                name: safeInviteName,
                role: invite.role,
                isActive: true,
                assignedBy: invite.createdBy,
                createdAt: serverTimestamp(),
                updatedAt: serverTimestamp(),
              });
              batch.delete(inviteRef);
              batch.delete(doc(db, 'role_requests', fbUser.uid));
              await batch.commit();
              setFirebaseStaffRole(invite.role);
              setIsAccountDisabled(false);
              setMyRoleRequest(null);
              return true;
            }
          } catch (err) {
            console.error('Gagal mengklaim undangan role:', err);
          }
        }

        try {
          const reqSnap = await getDoc(doc(db, 'role_requests', fbUser.uid));
          if (reqSnap.exists()) {
            setMyRoleRequest(reqSnap.data() as RoleRequest);
          } else {
            setMyRoleRequest(null);
          }
        } catch {
          setMyRoleRequest(null);
        }

        setFirebaseStaffRole(null);
        setIsAccountDisabled(false);
        setRoleReady(true);
        return false;
      } catch {
        const fallbackAdmin =
          normalizedEmail === PRIMARY_ADMIN_EMAIL && fbUser.emailVerified;
        setFirebaseStaffRole(fallbackAdmin ? 'admin' : null);
        setIsAccountDisabled(false);
        return fallbackAdmin;
      } finally {
        setRoleReady(true);
        delete resolveRoleInFlightRef.current[fbUser.uid];
      }
    })();

    resolveRoleInFlightRef.current[fbUser.uid] = task;
    return task;
  }, []);

  useEffect(() => {
    getRedirectResult(auth).catch(() => {
      // Ignore redirect fallback errors on boot
    });
    const unsubscribe = onAuthStateChanged(
      auth,
      async (fbUser) => {
        setRoleReady(false);
        setFirebaseUser(fbUser);
        if (!fbUser) {
          clearWorkspaceAccessToken();
          setHasWorkspaceToken(false);
        }
        try {
          await resolveUserRole(fbUser);
        } finally {
          setRoleReady(true);
          setAuthReady(true);
        }
      },
      (err) => {
        console.error('Auth listener error:', err);
        clearWorkspaceAccessToken();
        setHasWorkspaceToken(false);
        setFirebaseUser(null);
        setFirebaseStaffRole(null);
        setRoleReady(true);
        setAuthReady(true);
      }
    );
    return unsubscribe;
  }, [resolveUserRole]);

  // Live role watcher for logged-in Firebase staff
  useEffect(() => {
    if (!authReady || !roleReady || !firebaseUser) return;
    const unsubRole = onSnapshot(
      doc(db, 'admins', firebaseUser.uid),
      (snap) => {
        const normalizedEmail = (
          firebaseUser.email ||
          firebaseUser.providerData?.find((p) => Boolean(p?.email))?.email ||
          ''
        )
          .trim()
          .toLowerCase();
        if (normalizedEmail === PRIMARY_ADMIN_EMAIL && firebaseUser.emailVerified) {
          setFirebaseStaffRole('admin');
          setIsAccountDisabled(false);
          return;
        }
        if (snap.exists()) {
          const data = snap.data() as Omit<StaffAccount, 'uid'>;
          const recordEmail = (data.email || '').trim().toLowerCase();
          if (recordEmail && recordEmail !== normalizedEmail) {
            setFirebaseStaffRole(null);
            setIsAccountDisabled(false);
            return;
          }
          if (data.isActive === false) {
            setFirebaseStaffRole(null);
            setIsAccountDisabled(true);
          } else if (data.role === 'admin' && !firebaseUser.emailVerified) {
            setFirebaseStaffRole(null);
            setIsAccountDisabled(false);
          } else {
            setFirebaseStaffRole(data.role === 'admin' ? 'admin' : 'humas');
            setIsAccountDisabled(false);
          }
        } else {
          setFirebaseStaffRole(null);
          setIsAccountDisabled(false);
        }
      },
      () => {
        // Ignore read error when user has no role record yet
      }
    );
    return unsubRole;
  }, [authReady, roleReady, firebaseUser]);

  // Unified auth derivation (Firebase or Spreadsheet)
  const authSource: 'firebase' | 'spreadsheet' | null = firebaseUser
    ? 'firebase'
    : sheetUser && sheetSessionToken
      ? 'spreadsheet'
      : null;

  const user: PortalUser | null = useMemo(() => {
    if (firebaseUser) return firebaseUser;
    if (sheetUser && sheetSessionToken) {
      return {
        uid: sheetUser.uid,
        email: sheetUser.email,
        displayName: sheetUser.name,
        photoURL: null,
        emailVerified: true,
        providerData: [{ providerId: 'spreadsheet', email: sheetUser.email }],
      };
    }
    return null;
  }, [firebaseUser, sheetUser, sheetSessionToken]);

  const staffRole: StaffRole | null =
    authSource === 'spreadsheet'
      ? sheetUser?.isActive
        ? sheetUser.role
        : null
      : firebaseStaffRole;

  const currentUserEmail = (
    user?.email ||
    user?.providerData?.find((p) => Boolean(p?.email))?.email ||
    ''
  )
    .trim()
    .toLowerCase();

  const isPrimaryAdmin = Boolean(
    user && user.emailVerified && currentUserEmail === PRIMARY_ADMIN_EMAIL
  );
  const isAdmin = Boolean(
    user &&
      !isAccountDisabled &&
      (authSource === 'spreadsheet'
        ? staffRole === 'admin'
        : isPrimaryAdmin || (staffRole === 'admin' && user.emailVerified))
  );
  const isAuthorizedStaff = Boolean(
    user && !isAccountDisabled && (isAdmin || staffRole === 'humas')
  );
  const needsVerification = Boolean(
    authSource === 'firebase' &&
      user &&
      !user.emailVerified &&
      !isAuthorizedStaff &&
      !isAccountDisabled
  );
  const useSpreadsheetDb = useMemo(() => {
    void gasConfigVersion;
    return isGasConfigured();
  }, [gasConfigVersion]);

  const foreignSpreadsheetDetected = Boolean(
    spreadsheetOwnerEmail &&
      spreadsheetOwnerEmail.trim().toLowerCase() !== PRIMARY_ADMIN_EMAIL.toLowerCase() &&
      (!currentUserEmail || spreadsheetOwnerEmail.trim().toLowerCase() !== currentUserEmail)
  );

  // Collections state (Firestore)
  const [liveMou, setLiveMou] = useState<MouPartner[]>([]);
  const [liveGallery, setLiveGallery] = useState<ActivityGallery[]>([]);
  const [livePublications, setLivePublications] = useState<PublicationProof[]>([]);
  const [liveInquiries, setLiveInquiries] = useState<PartnershipInquiry[]>([]);
  const [fbStaffAccounts, setFbStaffAccounts] = useState<StaffAccount[]>([]);
  const [adminCredentials, setAdminCredentials] = useState<Record<string, AdminCredential>>({});
  const [fbRoleInvites, setFbRoleInvites] = useState<RoleInvite[]>([]);
  const [fbRoleRequests, setFbRoleRequests] = useState<RoleRequest[]>([]);
  const [dismissedDemoIds, setDismissedDemoIds] = useState<Record<string, boolean>>({});
  const [loadedFlags, setLoadedFlags] = useState({
    mou: false,
    gallery: false,
    pubs: false,
  });

  // Collections state (Spreadsheet)
  const [sheetDataLoaded, setSheetDataLoaded] = useState(false);
  const [sheetMou, setSheetMou] = useState<MouPartner[]>([]);
  const [sheetGallery, setSheetGallery] = useState<ActivityGallery[]>([]);
  const [sheetPublications, setSheetPublications] = useState<PublicationProof[]>([]);
  const [sheetInquiries, setSheetInquiries] = useState<PartnershipInquiry[]>([]);
  const [sheetStaffLists, setSheetStaffLists] = useState<SpreadsheetStaffLists>({
    staffAccounts: [],
    roleInvites: [],
    roleRequests: [],
  });

  const applySheetStaffLists = useCallback((lists: SpreadsheetStaffLists) => {
    setSheetStaffLists({
      staffAccounts: lists.staffAccounts || [],
      roleInvites: lists.roleInvites || [],
      roleRequests: lists.roleRequests || [],
    });
    if (lists.spreadsheetUrl) {
      setSpreadsheetUrl(lists.spreadsheetUrl);
    }
  }, []);

  const refreshSpreadsheetData = useCallback(
    async (authOverride?: GasAuthContext | string, retryOnFail = false): Promise<boolean> => {
      if (sheetRefreshPromiseRef.current && !authOverride) {
        return sheetRefreshPromiseRef.current;
      }

      const run = async (): Promise<boolean> => {
        setSheetRefreshing(true);
        try {
          const token =
            typeof authOverride === 'string'
              ? authOverride
              : authOverride?.sessionToken ?? sheetSessionTokenRef.current;
          const resolvedAuth: GasAuthContext | undefined = authOverride
            ? typeof authOverride === 'string'
              ? { sessionToken: authOverride }
              : authOverride
            : await getGasAuthContext();

          let snap = await readAllFromSpreadsheet(resolvedAuth);
          if (!snap && retryOnFail) {
            await new Promise((r) => setTimeout(r, 1500));
            snap = await readAllFromSpreadsheet(resolvedAuth);
          }

          if (!snap) return false;

          lastSheetFetchAtRef.current = Date.now();
          setLastSheetRefreshAt(
            new Date().toLocaleTimeString('id-ID', {
              hour: '2-digit',
              minute: '2-digit',
              second: '2-digit',
            })
          );

          setSheetMou(snap.mouPartners);
          setSheetGallery(snap.activityGallery);
          setSheetPublications(snap.publicationProofs);
          if (snap.spreadsheetUrl) {
            setSpreadsheetUrl(snap.spreadsheetUrl);
          }
          setSheetDataLoaded(true);

          if (token && snap.sessionChecked) {
            if (snap.sessionValid === false) {
              sheetSessionTokenRef.current = '';
              setSheetSessionToken('');
              setSheetUser(null);
              setSheetStaffLists({ staffAccounts: [], roleInvites: [], roleRequests: [] });
              setSheetInquiries([]);
              setSessionNotice(
                'Sesi login Spreadsheet Anda telah berakhir atau akses diperbarui oleh Admin Sekolah. Silakan masuk kembali.'
              );
              return true;
            }
            if (snap.currentUser) {
              setSheetUser((prev) => {
                if (
                  prev &&
                  prev.uid === snap.currentUser!.uid &&
                  prev.role === snap.currentUser!.role &&
                  prev.name === snap.currentUser!.name &&
                  prev.isActive === snap.currentUser!.isActive
                ) {
                  return prev;
                }
                return snap.currentUser!;
              });
            }
            setSheetInquiries(snap.partnershipInquiries);
            if ((snap.currentUser?.role || '') === 'admin') {
              try {
                const users = await fetchSpreadsheetStaffUsers(token);
                applySheetStaffLists(users);
              } catch {
                // Non-blocking
              }
            }
          } else if (token) {
            setSheetInquiries(snap.partnershipInquiries);
          } else if (resolvedAuth?.firebaseIdToken && snap.partnershipInquiries.length > 0) {
            setSheetInquiries(snap.partnershipInquiries);
          }

          return true;
        } finally {
          setSheetRefreshing(false);
        }
      };

      const promise = run().finally(() => {
        if (sheetRefreshPromiseRef.current === promise) {
          sheetRefreshPromiseRef.current = null;
        }
      });
      sheetRefreshPromiseRef.current = promise;
      return promise;
    },
    [applySheetStaffLists, getGasAuthContext]
  );

  const refreshSpreadsheetNow = useCallback(
    () => refreshSpreadsheetData(undefined, true),
    [refreshSpreadsheetData]
  );

  // Public real-time Firestore listeners + initial Spreadsheet read (with automatic cold-start retry)
  useEffect(() => {
    const qMou = query(collection(db, 'mou_partners'), orderBy('createdAt', 'desc'), limit(50));
    const unsubMou = onSnapshot(
      qMou,
      (snap) => {
        setLiveMou(snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<MouPartner, 'id'>) })));
        setLoadedFlags((prev) => ({ ...prev, mou: true }));
      },
      () => setLoadedFlags((prev) => ({ ...prev, mou: true }))
    );

    const qGal = query(collection(db, 'activity_gallery'), orderBy('eventDate', 'desc'), limit(50));
    const unsubGal = onSnapshot(
      qGal,
      (snap) => {
        setLiveGallery(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<ActivityGallery, 'id'>) }))
        );
        setLoadedFlags((prev) => ({ ...prev, gallery: true }));
      },
      () => setLoadedFlags((prev) => ({ ...prev, gallery: true }))
    );

    const qPub = query(
      collection(db, 'publication_proofs'),
      orderBy('publishedDate', 'desc'),
      limit(50)
    );
    const unsubPub = onSnapshot(
      qPub,
      (snap) => {
        setLivePublications(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<PublicationProof, 'id'>) }))
        );
        setLoadedFlags((prev) => ({ ...prev, pubs: true }));
      },
      () => setLoadedFlags((prev) => ({ ...prev, pubs: true }))
    );

    // Load public Spreadsheet snapshot with retry for reliable mobile/cold-start loading
    refreshSpreadsheetData(undefined, true).catch(() => {});

    return () => {
      unsubMou();
      unsubGal();
      unsubPub();
    };
  }, [refreshSpreadsheetData]);

  // Staff-only Firestore listener for partnership inquiries
  useEffect(() => {
    if (authSource !== 'firebase' || !authReady || !roleReady || !isAuthorizedStaff) {
      setLiveInquiries([]);
      return;
    }

    const qInq = query(
      collection(db, 'partnership_inquiries'),
      orderBy('createdAt', 'desc'),
      limit(50)
    );
    const unsubInq = onSnapshot(
      qInq,
      (snap) => {
        setLiveInquiries(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<PartnershipInquiry, 'id'>) }))
        );
      },
      (error) => {
        reportListenerError(error, OperationType.LIST, 'partnership_inquiries');
      }
    );
    return unsubInq;
  }, [authSource, authReady, roleReady, isAuthorizedStaff, reportListenerError]);

  // Staff-only Firestore listener for linked Spreadsheet binding (/app_settings/spreadsheet)
  useEffect(() => {
    if (authSource !== 'firebase' || !authReady || !roleReady || !isAuthorizedStaff) {
      return;
    }

    const unsubSetting = onSnapshot(
      doc(db, 'app_settings', 'spreadsheet'),
      (snap) => {
        if (!snap.exists()) {
          if (!isGasConfigured()) {
            setSpreadsheetId('');
            setSpreadsheetUrl('');
            setSpreadsheetTitle('HumasLoka_Database_Rekap');
            setSpreadsheetOwnerEmail('');
            setLastSheetSyncAt('');
            clearStoredSpreadsheetMeta();
          }
          return;
        }
        const data = snap.data() as {
          spreadsheetId?: string;
          spreadsheetUrl?: string;
          spreadsheetTitle?: string;
          ownerEmail?: string;
          lastSyncedAt?: string;
        };
        const nextId = (data.spreadsheetId || '').trim();
        const nextUrl = (data.spreadsheetUrl || '').trim();
        const nextTitle = (data.spreadsheetTitle || 'HumasLoka_Database_Rekap').trim();
        const nextOwner = (data.ownerEmail || '').trim().toLowerCase();
        const nextSync = (data.lastSyncedAt || '').trim();

        setSpreadsheetId(nextId);
        setSpreadsheetUrl(nextUrl);
        setSpreadsheetTitle(nextTitle);
        setSpreadsheetOwnerEmail(nextOwner);
        if (nextSync) setLastSheetSyncAt(nextSync);

        if (nextId && nextUrl && nextOwner === PRIMARY_ADMIN_EMAIL.toLowerCase()) {
          saveStoredSpreadsheetMeta({
            spreadsheetId: nextId,
            spreadsheetUrl: nextUrl,
            spreadsheetTitle: nextTitle,
            ownerEmail: nextOwner,
            lastSyncedAt: nextSync,
          });
        } else if (nextOwner && nextOwner !== PRIMARY_ADMIN_EMAIL.toLowerCase()) {
          clearStoredSpreadsheetMeta();
        }
      },
      () => {
        // Non-blocking: ignore if rules or document are not ready
      }
    );

    return unsubSetting;
  }, [authSource, authReady, roleReady, isAuthorizedStaff]);

  // Strict Admin-only Firestore listeners for Pengaturan Role & Credentials
  useEffect(() => {
    if (
      authSource !== 'firebase' ||
      !authReady ||
      !roleReady ||
      !isAdmin ||
      !firebaseUser?.emailVerified
    ) {
      setFbStaffAccounts([]);
      setAdminCredentials({});
      setFbRoleInvites([]);
      setFbRoleRequests([]);
      return;
    }

    const unsubStaff = onSnapshot(
      query(collection(db, 'admins'), limit(50)),
      (snap) => {
        setFbStaffAccounts(
          snap.docs.map((d) => ({ uid: d.id, ...(d.data() as Omit<StaffAccount, 'uid'>) }))
        );
      },
      (error) => reportListenerError(error, OperationType.LIST, 'admins')
    );

    const unsubCreds = onSnapshot(
      query(collection(db, 'admin_credentials'), limit(50)),
      (snap) => {
        const map: Record<string, AdminCredential> = {};
        snap.docs.forEach((d) => {
          map[d.id] = { uid: d.id, ...(d.data() as Omit<AdminCredential, 'uid'>) };
        });
        setAdminCredentials(map);
      },
      (error) => reportListenerError(error, OperationType.LIST, 'admin_credentials')
    );

    const unsubInvites = onSnapshot(
      query(collection(db, 'role_invites'), limit(50)),
      (snap) => {
        setFbRoleInvites(snap.docs.map((d) => d.data() as RoleInvite));
      },
      (error) => reportListenerError(error, OperationType.LIST, 'role_invites')
    );

    const unsubRequests = onSnapshot(
      query(collection(db, 'role_requests'), orderBy('createdAt', 'desc'), limit(50)),
      (snap) => {
        setFbRoleRequests(snap.docs.map((d) => d.data() as RoleRequest));
      },
      (error) => reportListenerError(error, OperationType.LIST, 'role_requests')
    );

    return () => {
      unsubStaff();
      unsubCreds();
      unsubInvites();
      unsubRequests();
    };
  }, [authSource, authReady, roleReady, isAdmin, reportListenerError]);

  // Refresh Spreadsheet data & staff directory when logging in (Spreadsheet or Firebase)
  useEffect(() => {
    if (!useSpreadsheetDb) return;
    if (authSource === 'spreadsheet' && sheetSessionToken) {
      refreshSpreadsheetData(sheetSessionToken).catch(() => {});
      return;
    }
    if (authSource === 'firebase' && authReady && roleReady && isAuthorizedStaff) {
      refreshSpreadsheetData().catch(() => {});
    }
  }, [
    useSpreadsheetDb,
    authSource,
    sheetSessionToken,
    authReady,
    roleReady,
    isAuthorizedStaff,
    refreshSpreadsheetData,
  ]);

  // Cross-device auto-sync for Google Spreadsheet database (on tab focus, visibilitychange, and 35s polling)
  useEffect(() => {
    if (typeof window === 'undefined' || !useSpreadsheetDb) return;
    if (!isAuthorizedStaff && !gasAuthStatus.supportsAuth) return;

    const triggerSyncIfStale = () => {
      if (document.visibilityState !== 'visible') return;
      if (Date.now() - lastSheetFetchAtRef.current < 10000) return;
      refreshSpreadsheetData().catch(() => {});
    };

    const onVisibility = () => {
      if (document.visibilityState === 'visible') {
        triggerSyncIfStale();
      }
    };

    window.addEventListener('focus', triggerSyncIfStale);
    document.addEventListener('visibilitychange', onVisibility);
    const timer = window.setInterval(() => {
      if (document.visibilityState === 'visible') {
        refreshSpreadsheetData().catch(() => {});
      }
    }, 35000);

    return () => {
      window.removeEventListener('focus', triggerSyncIfStale);
      document.removeEventListener('visibilitychange', onVisibility);
      window.clearInterval(timer);
    };
  }, [useSpreadsheetDb, isAuthorizedStaff, gasAuthStatus.supportsAuth, refreshSpreadsheetData]);

  // Unified staff lists for Admin Panel
  const staffAccounts = authSource === 'spreadsheet' ? sheetStaffLists.staffAccounts : fbStaffAccounts;
  const roleInvites = authSource === 'spreadsheet' ? sheetStaffLists.roleInvites : fbRoleInvites;
  const roleRequests = authSource === 'spreadsheet' ? sheetStaffLists.roleRequests : fbRoleRequests;

  // Auth actions (Firebase)
  const loginWithEmail = async (email: string, password: string): Promise<boolean> => {
    const cred = await signInWithEmailAndPassword(auth, email.trim().toLowerCase(), password);
    setFirebaseUser(cred.user);
    return resolveUserRole(cred.user);
  };

  const registerWithEmail = async (name: string, email: string, password: string) => {
    const cleanEmail = email.trim().toLowerCase();
    const cleanName = name.trim().slice(0, 100);
    const cred = await createUserWithEmailAndPassword(auth, cleanEmail, password);
    if (cleanName) {
      await updateProfile(cred.user, { displayName: cleanName }).catch(() => {});
    }
    await sendEmailVerification(cred.user).catch(() => {});
    setFirebaseUser(cred.user);
    setUserRevision((prev) => prev + 1);
    await resolveUserRole(cred.user);
  };

  const loginWithGoogle = async (loginHint?: string): Promise<boolean> => {
    const fbUser = await signInWithGoogleBasic(loginHint);
    setFirebaseUser(fbUser);
    return resolveUserRole(fbUser);
  };

  const connectGoogleWorkspace = async (): Promise<boolean> => {
    const hint = currentUserEmail || PRIMARY_ADMIN_EMAIL;
    const { user: fbUser, accessToken } = await signInWithGoogleWorkspace(hint);
    const activeToken = Boolean(accessToken || getWorkspaceAccessToken());
    setHasWorkspaceToken(activeToken);
    setFirebaseUser(fbUser);
    await resolveUserRole(fbUser);
    return activeToken;
  };

  // Auth actions (Spreadsheet)
  const activateSpreadsheetSession = useCallback(
    async (sessionToken: string, sessionUser: SpreadsheetUserSession, sheetUrl?: string) => {
      sheetSessionTokenRef.current = sessionToken;
      setSheetSessionToken(sessionToken);
      setSheetUser(sessionUser);
      setSessionNotice('');
      setIsAccountDisabled(false);
      setFirestoreIssue('');
      if (sheetUrl) setSpreadsheetUrl(sheetUrl);
      await refreshSpreadsheetData(sessionToken);
    },
    [refreshSpreadsheetData]
  );

  const loginWithSpreadsheet = async (email: string, password: string): Promise<boolean> => {
    const res = await loginViaSpreadsheet(email, password);
    await activateSpreadsheetSession(res.sessionToken, res.user, res.spreadsheetUrl);
    return Boolean(res.user.isActive && (res.user.role === 'admin' || res.user.role === 'humas'));
  };

  const claimPrimaryAdminSpreadsheet = async (password: string, name?: string): Promise<boolean> => {
    const res = await claimPrimaryAdminViaSpreadsheet({
      email: PRIMARY_ADMIN_EMAIL,
      password,
      name: name || 'Admin Utama Sekolah',
    });
    await activateSpreadsheetSession(res.sessionToken, res.user, res.spreadsheetUrl);
    setGasAuthStatus((prev) => ({ ...prev, primaryAdminClaimed: true, supportsAuth: true }));
    return true;
  };

  const registerWithSpreadsheet = async (
    name: string,
    email: string,
    password: string
  ): Promise<string> => {
    const res = await registerViaSpreadsheet({ name, email, password });
    if (res.spreadsheetUrl) setSpreadsheetUrl(res.spreadsheetUrl);
    return res.message;
  };

  const resendVerification = async () => {
    if (auth.currentUser && !auth.currentUser.emailVerified) {
      await sendEmailVerification(auth.currentUser);
    }
  };

  const refreshUserStatus = async (): Promise<boolean> => {
    if (authSource === 'spreadsheet') {
      await refreshSpreadsheetData();
      return Boolean(sheetUser?.isActive);
    }
    if (!auth.currentUser) return false;
    await auth.currentUser.reload();
    await auth.currentUser.getIdToken(true).catch(() => {});
    setFirebaseUser(auth.currentUser);
    setUserRevision((prev) => prev + 1);
    return resolveUserRole(auth.currentUser);
  };

  const requestPasswordReset = async (email: string) => {
    if (authSource === 'spreadsheet') {
      throw new Error(
        'Di mode Data Spreadsheet, atur ulang kata sandi dilakukan oleh Admin Sekolah melalui menu Tambah & Kelola User → Sandi.'
      );
    }
    await sendPasswordResetEmail(auth, email.trim().toLowerCase());
  };

  const logout = async () => {
    resolveRoleInFlightRef.current = {};
    clearWorkspaceAccessToken();
    setHasWorkspaceToken(false);
    if (sheetSessionTokenRef.current) {
      const tokenToRevoke = sheetSessionTokenRef.current;
      sheetSessionTokenRef.current = '';
      setSheetSessionToken('');
      setSheetUser(null);
      setSheetStaffLists({ staffAccounts: [], roleInvites: [], roleRequests: [] });
      setSheetInquiries([]);
      logoutViaSpreadsheet(tokenToRevoke).catch(() => {});
    }
    if (auth.currentUser) {
      await signOut(auth).catch(() => {});
    }
    setFirebaseUser(null);
    setFirebaseStaffRole(null);
    setIsAccountDisabled(false);
    setMyRoleRequest(null);
    setFirestoreIssue('');
    setListenerError(null);
    setSpreadsheetId('');
    setSpreadsheetUrl('');
    setSpreadsheetTitle('HumasLoka_Database_Rekap');
    setSpreadsheetOwnerEmail('');
    setLastSheetSyncAt('');
  };

  const submitRoleRequest = async (name: string, requestedNote: string) => {
    if (!auth.currentUser || !auth.currentUser.emailVerified) {
      throw new Error('Akun harus login dan terverifikasi email terlebih dahulu.');
    }
    const uid = auth.currentUser.uid;
    const email = (
      auth.currentUser.email ||
      auth.currentUser.providerData?.find((p) => Boolean(p?.email))?.email ||
      ''
    )
      .trim()
      .toLowerCase();
    const rawName = name.trim().slice(0, 100);
    const safeName = rawName.length >= 2 ? rawName : 'Staf Sekolah';
    const rawNote = requestedNote.trim().slice(0, 300);
    const safeNote = rawNote.length >= 2 ? rawNote : 'Pengajuan akses Staf HUMAS';
    const payload: RoleRequest = {
      uid,
      email,
      name: safeName,
      requestedNote: safeNote,
      status: 'Menunggu',
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    };
    try {
      await setDoc(doc(db, 'role_requests', uid), payload);
      setMyRoleRequest(payload);
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, `role_requests/${uid}`);
    }
  };

  const uploadAssetToDrive = useCallback(
    async (
      file: File,
      folder: DriveFileFolder,
      onProgress?: (percent: number, label: string) => void
    ): Promise<DriveUploadResult> => {
      const authCtx = await getGasAuthContext();
      return uploadFileToDrive(file, folder, onProgress, authCtx);
    },
    [getGasAuthContext]
  );

  // Content Mutations (Support both Spreadsheet & Firebase modes)
  const saveMouPartner = async (
    data: Omit<MouPartner, 'id' | 'createdAt' | 'updatedAt' | 'createdBy'>,
    existingId?: string
  ) => {
    if (!isAuthorizedStaff) {
      throw new Error('Hanya Admin atau Staf HUMAS aktif yang dapat menyimpan data MoU.');
    }
    const cleanPayload = {
      partnerName: data.partnerName.trim().slice(0, 150),
      category: data.category,
      mouNumber: data.mouNumber.trim().slice(0, 80),
      scope: data.scope.trim().slice(0, 600),
      startDate: data.startDate,
      endDate: data.endDate,
      status: data.status,
      logoDriveId: data.logoDriveId.slice(0, 128),
      logoUrl: data.logoUrl.slice(0, 500),
      pdfDriveId: data.pdfDriveId.slice(0, 128),
      pdfPreviewUrl: data.pdfPreviewUrl.slice(0, 500),
    };

    const authCtx = await getGasAuthContext();

    if (authSource === 'spreadsheet' || useSpreadsheetDb) {
      const savedId =
        existingId && !existingId.startsWith('demo-') ? existingId : `mou_${Date.now()}`;
      const record: MouPartner = {
        id: savedId,
        ...cleanPayload,
        createdAt: new Date().toISOString().slice(0, 10),
        createdBy: user?.uid || 'spreadsheet',
      };
      const meta = await syncRecordToSpreadsheet(
        'mou_partners',
        'upsert',
        { record: record as unknown as Record<string, unknown> },
        authCtx,
        true
      );
      captureSheetMeta(meta);
      setSheetMou((prev) => {
        const exists = prev.some((m) => m.id === savedId);
        return exists ? prev.map((m) => (m.id === savedId ? record : m)) : [record, ...prev];
      });
      setSheetDataLoaded(true);

      // Optional non-blocking backup mirror to Firestore if authenticated via Firebase
      if (authSource === 'firebase' && firestoreConnected && auth.currentUser) {
        if (existingId && liveMou.some((m) => m.id === existingId)) {
          updateDoc(doc(db, 'mou_partners', existingId), {
            ...cleanPayload,
            updatedAt: serverTimestamp(),
          }).catch(() => {});
        } else {
          setDoc(doc(db, 'mou_partners', savedId), {
            ...cleanPayload,
            createdBy: auth.currentUser.uid,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          }).catch(() => {});
        }
      }
      return;
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login terlebih dahulu.');
    }

    try {
      let savedId = existingId;
      if (existingId && !existingId.startsWith('demo-')) {
        await updateDoc(doc(db, 'mou_partners', existingId), {
          ...cleanPayload,
          updatedAt: serverTimestamp(),
        });
      } else {
        const ref = await addDoc(collection(db, 'mou_partners'), {
          ...cleanPayload,
          createdBy: auth.currentUser.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        savedId = ref.id;
      }
      if (savedId) {
        syncRecordToSpreadsheet(
          'mou_partners',
          'upsert',
          { record: { id: savedId, ...cleanPayload } },
          authCtx
        ).then(captureSheetMeta);
      }
    } catch (error) {
      handleFirestoreError(
        error,
        existingId ? OperationType.UPDATE : OperationType.CREATE,
        'mou_partners'
      );
    }
  };

  const removeMouPartner = async (partner: MouPartner) => {
    if (!isAuthorizedStaff) throw new Error('Akses ditolak.');
    if (partner.isDemo) {
      setDismissedDemoIds((prev) => ({ ...prev, [partner.id]: true }));
      return;
    }
    const authCtx = await getGasAuthContext();

    if (authSource === 'spreadsheet' || useSpreadsheetDb) {
      const meta = await syncRecordToSpreadsheet(
        'mou_partners',
        'delete',
        { id: partner.id },
        authCtx,
        true
      );
      captureSheetMeta(meta);
      await Promise.all([
        deleteDriveFile(partner.pdfDriveId, authCtx),
        deleteDriveFile(partner.logoDriveId, authCtx),
      ]);
      setSheetMou((prev) => prev.filter((m) => m.id !== partner.id));
      if (authSource === 'firebase' && firestoreConnected && liveMou.some((m) => m.id === partner.id)) {
        deleteDoc(doc(db, 'mou_partners', partner.id)).catch(() => {});
      }
      return;
    }

    try {
      await deleteDoc(doc(db, 'mou_partners', partner.id));
      await Promise.all([
        deleteDriveFile(partner.pdfDriveId, authCtx),
        deleteDriveFile(partner.logoDriveId, authCtx),
      ]);
      syncRecordToSpreadsheet('mou_partners', 'delete', { id: partner.id }, authCtx).then(
        captureSheetMeta
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `mou_partners/${partner.id}`);
    }
  };

  const addActivityGallery = async (
    data: Omit<ActivityGallery, 'id' | 'createdAt' | 'updatedAt' | 'createdBy'>
  ) => {
    if (!isAuthorizedStaff) {
      throw new Error('Hanya Admin atau Staf HUMAS aktif yang dapat mengunggah dokumentasi.');
    }
    const cleanPayload = {
      title: data.title.trim().slice(0, 160),
      category: data.category,
      eventDate: data.eventDate,
      location: data.location.trim().slice(0, 120),
      description: data.description.trim().slice(0, 1000),
      images: data.images.slice(0, 10),
    };
    const authCtx = await getGasAuthContext();

    if (authSource === 'spreadsheet' || useSpreadsheetDb) {
      const savedId = `gal_${Date.now()}`;
      const record: ActivityGallery = {
        id: savedId,
        ...cleanPayload,
        createdAt: new Date().toISOString().slice(0, 10),
        createdBy: user?.uid || 'spreadsheet',
      };
      const meta = await syncRecordToSpreadsheet(
        'activity_gallery',
        'upsert',
        { record: record as unknown as Record<string, unknown> },
        authCtx,
        true
      );
      captureSheetMeta(meta);
      setSheetGallery((prev) => [record, ...prev]);
      setSheetDataLoaded(true);

      if (authSource === 'firebase' && firestoreConnected && auth.currentUser) {
        setDoc(doc(db, 'activity_gallery', savedId), {
          ...cleanPayload,
          createdBy: auth.currentUser.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        }).catch(() => {});
      }
      return;
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login terlebih dahulu.');
    }
    try {
      const ref = await addDoc(collection(db, 'activity_gallery'), {
        ...cleanPayload,
        createdBy: auth.currentUser.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      syncRecordToSpreadsheet(
        'activity_gallery',
        'upsert',
        { record: { id: ref.id, ...cleanPayload } },
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, 'activity_gallery');
    }
  };

  const removeActivityGallery = async (item: ActivityGallery) => {
    if (!isAuthorizedStaff) throw new Error('Akses ditolak.');
    if (item.isDemo) {
      setDismissedDemoIds((prev) => ({ ...prev, [item.id]: true }));
      return;
    }
    const authCtx = await getGasAuthContext();

    if (authSource === 'spreadsheet' || useSpreadsheetDb) {
      const meta = await syncRecordToSpreadsheet(
        'activity_gallery',
        'delete',
        { id: item.id },
        authCtx,
        true
      );
      captureSheetMeta(meta);
      await Promise.all(item.images.map((img) => deleteDriveFile(img.driveId, authCtx)));
      setSheetGallery((prev) => prev.filter((g) => g.id !== item.id));
      if (authSource === 'firebase' && firestoreConnected && liveGallery.some((g) => g.id === item.id)) {
        deleteDoc(doc(db, 'activity_gallery', item.id)).catch(() => {});
      }
      return;
    }

    try {
      await deleteDoc(doc(db, 'activity_gallery', item.id));
      await Promise.all(item.images.map((img) => deleteDriveFile(img.driveId, authCtx)));
      syncRecordToSpreadsheet('activity_gallery', 'delete', { id: item.id }, authCtx).then(
        captureSheetMeta
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `activity_gallery/${item.id}`);
    }
  };

  const addPublicationProof = async (
    data: Omit<PublicationProof, 'id' | 'createdAt' | 'updatedAt' | 'createdBy'>
  ) => {
    if (!isAuthorizedStaff) {
      throw new Error('Hanya Admin atau Staf HUMAS aktif yang dapat menambah bukti publikasi.');
    }
    const cleanPayload = {
      title: data.title.trim().slice(0, 180),
      mediaName: data.mediaName.trim().slice(0, 100),
      publishedDate: data.publishedDate,
      articleUrl: data.articleUrl.trim().slice(0, 500),
      screenshotDriveId: data.screenshotDriveId.slice(0, 128),
      screenshotUrl: data.screenshotUrl.slice(0, 500),
    };
    const authCtx = await getGasAuthContext();

    if (authSource === 'spreadsheet' || useSpreadsheetDb) {
      const savedId = `pub_${Date.now()}`;
      const record: PublicationProof = {
        id: savedId,
        ...cleanPayload,
        createdAt: new Date().toISOString().slice(0, 10),
        createdBy: user?.uid || 'spreadsheet',
      };
      const meta = await syncRecordToSpreadsheet(
        'publication_proofs',
        'upsert',
        { record: record as unknown as Record<string, unknown> },
        authCtx,
        true
      );
      captureSheetMeta(meta);
      setSheetPublications((prev) => [record, ...prev]);
      setSheetDataLoaded(true);

      if (authSource === 'firebase' && firestoreConnected && auth.currentUser) {
        setDoc(doc(db, 'publication_proofs', savedId), {
          ...cleanPayload,
          createdBy: auth.currentUser.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        }).catch(() => {});
      }
      return;
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login terlebih dahulu.');
    }
    try {
      const ref = await addDoc(collection(db, 'publication_proofs'), {
        ...cleanPayload,
        createdBy: auth.currentUser.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      syncRecordToSpreadsheet(
        'publication_proofs',
        'upsert',
        { record: { id: ref.id, ...cleanPayload } },
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, 'publication_proofs');
    }
  };

  const removePublicationProof = async (item: PublicationProof) => {
    if (!isAuthorizedStaff) throw new Error('Akses ditolak.');
    if (item.isDemo) {
      setDismissedDemoIds((prev) => ({ ...prev, [item.id]: true }));
      return;
    }
    const authCtx = await getGasAuthContext();

    if (authSource === 'spreadsheet' || useSpreadsheetDb) {
      const meta = await syncRecordToSpreadsheet(
        'publication_proofs',
        'delete',
        { id: item.id },
        authCtx,
        true
      );
      captureSheetMeta(meta);
      await deleteDriveFile(item.screenshotDriveId, authCtx);
      setSheetPublications((prev) => prev.filter((p) => p.id !== item.id));
      if (authSource === 'firebase' && firestoreConnected && livePublications.some((p) => p.id === item.id)) {
        deleteDoc(doc(db, 'publication_proofs', item.id)).catch(() => {});
      }
      return;
    }

    try {
      await deleteDoc(doc(db, 'publication_proofs', item.id));
      await deleteDriveFile(item.screenshotDriveId, authCtx);
      syncRecordToSpreadsheet('publication_proofs', 'delete', { id: item.id }, authCtx).then(
        captureSheetMeta
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `publication_proofs/${item.id}`);
    }
  };

  const submitPartnershipInquiry = async (
    data: Omit<PartnershipInquiry, 'id' | 'status' | 'createdAt' | 'updatedAt'>
  ) => {
    const cleanPayload = {
      organizationName: data.organizationName.trim().slice(0, 150),
      picName: data.picName.trim().slice(0, 120),
      email: data.email.trim().slice(0, 150),
      phone: data.phone.trim().slice(0, 30),
      collaborationType: data.collaborationType,
      message: data.message.trim().slice(0, 2000),
      status: 'Baru' as InquiryStatus,
    };
    const savedId = `inq_${Date.now()}`;

    if (useSpreadsheetDb) {
      const record: PartnershipInquiry = {
        id: savedId,
        ...cleanPayload,
        createdAt: new Date().toISOString().slice(0, 10),
      };
      const meta = await syncRecordToSpreadsheet(
        'partnership_inquiries',
        'upsert',
        { record: record as unknown as Record<string, unknown>, isPublicSubmit: true },
        undefined,
        true
      );
      captureSheetMeta(meta);
      setSheetInquiries((prev) => [record, ...prev]);

      if (firestoreConnected) {
        setDoc(doc(db, 'partnership_inquiries', savedId), {
          ...cleanPayload,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        }).catch(() => {});
      }
      return;
    }

    let firestoreSaved = false;
    let finalId = savedId;
    if (firestoreConnected) {
      try {
        const ref = await Promise.race([
          addDoc(collection(db, 'partnership_inquiries'), {
            ...cleanPayload,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          }),
          new Promise<never>((_, reject) =>
            setTimeout(() => reject(new Error('firestore_timeout')), 5000)
          ),
        ]);
        finalId = ref.id;
        firestoreSaved = true;
      } catch (error) {
        if (!gasAuthStatus.reachable) {
          handleFirestoreError(error, OperationType.CREATE, 'partnership_inquiries');
        }
      }
    }

    const meta = await syncRecordToSpreadsheet(
      'partnership_inquiries',
      'upsert',
      { record: { id: finalId, ...cleanPayload }, isPublicSubmit: true },
      undefined,
      !firestoreSaved
    );
    captureSheetMeta(meta);
  };

  const updateInquiryStatus = async (id: string, status: InquiryStatus) => {
    if (!isAuthorizedStaff) throw new Error('Akses ditolak.');
    if (id.startsWith('demo-')) return;
    const authCtx = await getGasAuthContext();

    if (authSource === 'spreadsheet' || useSpreadsheetDb) {
      const existingInq =
        sheetInquiries.find((q) => q.id === id) || liveInquiries.find((q) => q.id === id);
      if (!existingInq) return;
      const updated: PartnershipInquiry = { ...existingInq, status };
      const meta = await syncRecordToSpreadsheet(
        'partnership_inquiries',
        'upsert',
        { record: updated as unknown as Record<string, unknown> },
        authCtx,
        true
      );
      captureSheetMeta(meta);
      setSheetInquiries((prev) =>
        prev.some((q) => q.id === id)
          ? prev.map((q) => (q.id === id ? updated : q))
          : [updated, ...prev]
      );
      if (authSource === 'firebase' && firestoreConnected && liveInquiries.some((q) => q.id === id)) {
        updateDoc(doc(db, 'partnership_inquiries', id), {
          status,
          updatedAt: serverTimestamp(),
        }).catch(() => {});
      }
      return;
    }

    try {
      await updateDoc(doc(db, 'partnership_inquiries', id), {
        status,
        updatedAt: serverTimestamp(),
      });
      const existingInq = liveInquiries.find((q) => q.id === id);
      if (existingInq) {
        syncRecordToSpreadsheet(
          'partnership_inquiries',
          'upsert',
          { record: { ...existingInq, status } },
          authCtx
        ).then(captureSheetMeta);
      }
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, `partnership_inquiries/${id}`);
    }
  };

  const removeInquiry = async (id: string) => {
    if (!isAuthorizedStaff) throw new Error('Akses ditolak.');
    if (id.startsWith('demo-')) {
      setDismissedDemoIds((prev) => ({ ...prev, [id]: true }));
      return;
    }
    const authCtx = await getGasAuthContext();

    if (authSource === 'spreadsheet' || useSpreadsheetDb) {
      const meta = await syncRecordToSpreadsheet(
        'partnership_inquiries',
        'delete',
        { id },
        authCtx,
        true
      );
      captureSheetMeta(meta);
      setSheetInquiries((prev) => prev.filter((q) => q.id !== id));
      if (authSource === 'firebase' && firestoreConnected && liveInquiries.some((q) => q.id === id)) {
        deleteDoc(doc(db, 'partnership_inquiries', id)).catch(() => {});
      }
      return;
    }

    try {
      await deleteDoc(doc(db, 'partnership_inquiries', id));
      syncRecordToSpreadsheet('partnership_inquiries', 'delete', { id }, authCtx).then(
        captureSheetMeta
      );
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `partnership_inquiries/${id}`);
    }
  };

  const buildMergedStaffRows = useCallback(
    (
      accounts: StaffAccount[],
      invites: RoleInvite[],
      requests: RoleRequest[],
      passwordOverrides?: Record<string, string>
    ): SpreadsheetStaffRowPayload[] => {
      const seenEmails = new Set<string>();
      const rows: SpreadsheetStaffRowPayload[] = [];

      accounts.forEach((acc) => {
        const cleanEmail = acc.email.trim().toLowerCase();
        if (cleanEmail) seenEmails.add(cleanEmail);
        const pass = passwordOverrides?.[cleanEmail] || adminCredentials[acc.uid]?.initialPassword;
        rows.push({
          uid: acc.uid,
          name: acc.name,
          email: cleanEmail,
          role: acc.role,
          isActive: acc.isActive,
          statusLabel: acc.isActive ? 'Aktif' : 'Nonaktif',
          ...(pass && pass.length >= 6 ? { password: pass } : {}),
        });
      });

      invites.forEach((inv) => {
        const cleanEmail = inv.email.trim().toLowerCase();
        if (!cleanEmail || seenEmails.has(cleanEmail)) return;
        seenEmails.add(cleanEmail);
        rows.push({
          uid: `invite:${cleanEmail}`,
          name: inv.name,
          email: cleanEmail,
          role: inv.role,
          isActive: true,
          statusLabel: 'Menunggu Login Google',
        });
      });

      requests.forEach((req) => {
        if (req.status !== 'Menunggu') return;
        const cleanEmail = req.email.trim().toLowerCase();
        if (!cleanEmail || seenEmails.has(cleanEmail)) return;
        seenEmails.add(cleanEmail);
        rows.push({
          uid: req.uid,
          name: req.name,
          email: cleanEmail,
          role: 'calon_staf',
          isActive: false,
          statusLabel: 'Menunggu Persetujuan',
        });
      });

      return rows;
    },
    [adminCredentials]
  );

  // --- Strict Admin-Only Role & User Management Actions ---
  const createStaffUserByAdmin = async (
    name: string,
    email: string,
    password: string,
    role: StaffRole
  ): Promise<{
    uid: string;
    mode: 'created_auth' | 'invited_google' | 'linked_existing' | 'invited_existing';
  }> => {
    if (!isAdmin) {
      throw new Error('Hanya Admin Sekolah yang berhak membuat akun staf.');
    }
    const cleanEmail = email.trim().toLowerCase();
    const rawName = name.trim().slice(0, 100);
    const cleanName = rawName.length >= 2 ? rawName : cleanEmail.split('@')[0]?.slice(0, 100) || 'Staf Sekolah';
    const safeName = cleanName.length >= 2 ? cleanName : 'Staf Sekolah';
    if (cleanEmail === PRIMARY_ADMIN_EMAIL) {
      throw new Error('Akun Admin Utama sudah memiliki akses admin permanen.');
    }
    if (password.length < 6) {
      throw new Error('Kata sandi minimal harus 6 karakter.');
    }

    if (authSource === 'spreadsheet') {
      const res = await upsertSpreadsheetStaffUser(sheetSessionTokenRef.current, {
        name: safeName,
        email: cleanEmail,
        role,
        password,
        isActive: true,
      });
      applySheetStaffLists(res);
      return { uid: res.uid || '', mode: 'created_auth' };
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login sebagai Admin Sekolah terlebih dahulu.');
    }

    const secondaryAuth = getSecondaryAuth();
    let newUid = '';
    try {
      const cred = await createUserWithEmailAndPassword(secondaryAuth, cleanEmail, password);
      newUid = cred.user.uid;
      await updateProfile(cred.user, { displayName: safeName }).catch(() => {});
      await sendEmailVerification(cred.user).catch(() => {});
      await signOut(secondaryAuth).catch(() => {});
    } catch (err) {
      await signOut(secondaryAuth).catch(() => {});
      const code = (err as { code?: string })?.code || '';
      const msg = err instanceof Error ? err.message : String(err);
      if (
        code === 'auth/operation-not-allowed' ||
        code === 'auth/admin-restricted-operation' ||
        msg.includes('auth/operation-not-allowed') ||
        msg.includes('auth/admin-restricted-operation')
      ) {
        await inviteStaffByEmail(cleanEmail, safeName, role);
        return { uid: '', mode: 'invited_google' };
      }
      if (code === 'auth/email-already-in-use' || msg.includes('auth/email-already-in-use')) {
        const existingUid =
          fbStaffAccounts.find((s) => s.email.trim().toLowerCase() === cleanEmail)?.uid ||
          fbRoleRequests.find((r) => r.email.trim().toLowerCase() === cleanEmail)?.uid ||
          '';
        if (existingUid) {
          await assignStaffByUid(existingUid, cleanEmail, safeName, role, password);
          return { uid: existingUid, mode: 'linked_existing' };
        }
        try {
          const signedInCred = await signInWithEmailAndPassword(secondaryAuth, cleanEmail, password);
          const recoveredUid = signedInCred.user.uid;
          await signOut(secondaryAuth).catch(() => {});
          await assignStaffByUid(recoveredUid, cleanEmail, safeName, role, password);
          return { uid: recoveredUid, mode: 'linked_existing' };
        } catch {
          await signOut(secondaryAuth).catch(() => {});
        }
        await inviteStaffByEmail(cleanEmail, safeName, role);
        return { uid: '', mode: 'invited_existing' };
      }
      if (code === 'auth/invalid-email' || msg.includes('auth/invalid-email')) {
        throw new Error('Format alamat email tidak valid.');
      }
      if (code === 'auth/weak-password' || msg.includes('auth/weak-password')) {
        throw new Error('Kata sandi terlalu lemah. Gunakan minimal 6 karakter.');
      }
      throw new Error(`Gagal membuat akun Firebase Auth: ${msg}`);
    }

    try {
      const batch = writeBatch(db);
      batch.set(doc(db, 'admins', newUid), {
        email: cleanEmail,
        name: safeName,
        role,
        isActive: true,
        assignedBy: auth.currentUser.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      batch.set(doc(db, 'admin_credentials', newUid), {
        email: cleanEmail,
        initialPassword: password.slice(0, 128),
        updatedBy: auth.currentUser.uid,
        updatedAt: serverTimestamp(),
      });
      if (fbRoleRequests.some((r) => r.uid === newUid && r.status !== 'Disetujui')) {
        batch.update(doc(db, 'role_requests', newUid), {
          status: 'Disetujui',
          updatedAt: serverTimestamp(),
        });
      }
      if (fbRoleInvites.some((inv) => inv.email.toLowerCase() === cleanEmail)) {
        batch.delete(doc(db, 'role_invites', cleanEmail));
      }
      await batch.commit();

      const nextAccounts: StaffAccount[] = [
        ...fbStaffAccounts.filter((s) => s.uid !== newUid),
        {
          uid: newUid,
          email: cleanEmail,
          name: safeName,
          role,
          isActive: true,
          assignedBy: auth.currentUser.uid,
          createdAt: new Date().toISOString(),
        },
      ];
      const nextInvites = fbRoleInvites.filter((inv) => inv.email.toLowerCase() !== cleanEmail);
      const nextRequests = fbRoleRequests.map((r) =>
        r.uid === newUid ? { ...r, status: 'Disetujui' as const } : r
      );
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(nextAccounts, nextInvites, nextRequests, { [cleanEmail]: password }),
        authCtx
      )
        .then(captureSheetMeta)
        .catch(() => {});

      return { uid: newUid, mode: 'created_auth' };
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, `admins/${newUid}`);
      return { uid: newUid, mode: 'created_auth' };
    }
  };

  const inviteStaffByEmail = async (email: string, name: string, role: StaffRole) => {
    if (!isAdmin) {
      throw new Error('Hanya Admin Sekolah yang berhak mengatur role.');
    }
    const cleanEmail = email.trim().toLowerCase();
    const rawName = name.trim().slice(0, 100);
    const cleanName = rawName.length >= 2 ? rawName : 'Staf Sekolah';
    if (cleanEmail === PRIMARY_ADMIN_EMAIL) {
      throw new Error('Akun Admin Utama sudah memiliki akses admin permanen.');
    }

    if (authSource === 'spreadsheet') {
      const res = await upsertSpreadsheetStaffUser(sheetSessionTokenRef.current, {
        name: cleanName,
        email: cleanEmail,
        role,
        isActive: true,
      });
      applySheetStaffLists(res);
      return;
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login sebagai Admin Sekolah terlebih dahulu.');
    }

    const existingStaff = fbStaffAccounts.find((s) => s.email.trim().toLowerCase() === cleanEmail);
    if (existingStaff) {
      await assignStaffByUid(existingStaff.uid, cleanEmail, cleanName, role);
      return;
    }
    const existingReq = fbRoleRequests.find((r) => r.email.trim().toLowerCase() === cleanEmail);
    if (existingReq) {
      await assignStaffByUid(existingReq.uid, cleanEmail, cleanName, role);
      return;
    }

    const alreadyInvited = fbRoleInvites.some((inv) => inv.email.trim().toLowerCase() === cleanEmail);
    try {
      const inviteRef = doc(db, 'role_invites', cleanEmail);
      if (alreadyInvited) {
        await updateDoc(inviteRef, {
          name: cleanName,
          role,
        });
      } else {
        await setDoc(inviteRef, {
          email: cleanEmail,
          name: cleanName,
          role,
          createdBy: auth.currentUser.uid,
          createdAt: serverTimestamp(),
        });
      }

      const nextInvites: RoleInvite[] = [
        ...fbRoleInvites.filter((inv) => inv.email.toLowerCase() !== cleanEmail),
        {
          email: cleanEmail,
          name: cleanName,
          role,
          createdBy: auth.currentUser.uid,
          createdAt: new Date().toISOString(),
        },
      ];
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(fbStaffAccounts, nextInvites, fbRoleRequests),
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, `role_invites/${cleanEmail}`);
    }
  };

  const assignStaffByUid = async (
    uid: string,
    email: string,
    name: string,
    role: StaffRole,
    initialPassword?: string
  ) => {
    if (!isAdmin) {
      throw new Error('Hanya Admin Sekolah yang berhak menetapkan role.');
    }
    const cleanUid = uid.trim();
    const cleanEmail = email.trim().toLowerCase();
    const rawName = name.trim().slice(0, 100);
    const cleanName = rawName.length >= 2 ? rawName : cleanEmail.split('@')[0]?.slice(0, 100) || 'Staf Sekolah';
    const safeName = cleanName.length >= 2 ? cleanName : 'Staf Sekolah';
    if (!cleanUid) {
      throw new Error('UID pengguna tidak ditemukan.');
    }
    if (cleanEmail === PRIMARY_ADMIN_EMAIL && !isPrimaryAdmin) {
      throw new Error('Akun Admin Utama tidak dapat diubah oleh admin lain.');
    }

    if (authSource === 'spreadsheet') {
      const res = await upsertSpreadsheetStaffUser(sheetSessionTokenRef.current, {
        uid: cleanUid,
        name: cleanName,
        email: cleanEmail,
        role,
        password: initialPassword?.trim(),
        isActive: true,
      });
      applySheetStaffLists(res);
      return;
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login sebagai Admin Sekolah terlebih dahulu.');
    }

    const existingAccount = fbStaffAccounts.find((s) => s.uid === cleanUid);
    const resolvedEmail = existingAccount ? existingAccount.email.toLowerCase() : cleanEmail;
    try {
      const batch = writeBatch(db);
      if (existingAccount) {
        batch.update(doc(db, 'admins', cleanUid), {
          name: safeName,
          role,
          isActive: true,
          assignedBy: auth.currentUser.uid,
          updatedAt: serverTimestamp(),
        });
      } else {
        batch.set(doc(db, 'admins', cleanUid), {
          email: resolvedEmail,
          name: safeName,
          role,
          isActive: true,
          assignedBy: auth.currentUser.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
      if (initialPassword && initialPassword.trim().length >= 6) {
        const hasCredDoc = Boolean(adminCredentials[cleanUid]);
        if (hasCredDoc) {
          batch.update(doc(db, 'admin_credentials', cleanUid), {
            initialPassword: initialPassword.trim().slice(0, 128),
            updatedBy: auth.currentUser.uid,
            updatedAt: serverTimestamp(),
          });
        } else {
          batch.set(doc(db, 'admin_credentials', cleanUid), {
            email: resolvedEmail,
            initialPassword: initialPassword.trim().slice(0, 128),
            updatedBy: auth.currentUser.uid,
            updatedAt: serverTimestamp(),
          });
        }
      }
      if (fbRoleRequests.some((r) => r.uid === cleanUid && r.status !== 'Disetujui')) {
        batch.update(doc(db, 'role_requests', cleanUid), {
          status: 'Disetujui',
          updatedAt: serverTimestamp(),
        });
      }
      if (fbRoleInvites.some((inv) => inv.email.toLowerCase() === resolvedEmail)) {
        batch.delete(doc(db, 'role_invites', resolvedEmail));
      }
      await batch.commit();

      const nextAccounts: StaffAccount[] = [
        ...fbStaffAccounts.filter((s) => s.uid !== cleanUid),
        {
          uid: cleanUid,
          email: resolvedEmail,
          name: safeName,
          role,
          isActive: true,
          assignedBy: auth.currentUser.uid,
          createdAt: existingAccount?.createdAt || new Date().toISOString(),
        },
      ];
      const nextInvites = fbRoleInvites.filter((inv) => inv.email.toLowerCase() !== resolvedEmail);
      const nextRequests = fbRoleRequests.map((r) =>
        r.uid === cleanUid ? { ...r, status: 'Disetujui' as const } : r
      );
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(
          nextAccounts,
          nextInvites,
          nextRequests,
          initialPassword && initialPassword.trim().length >= 6
            ? { [resolvedEmail]: initialPassword.trim() }
            : undefined
        ),
        authCtx
      )
        .then(captureSheetMeta)
        .catch(() => {});
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, `admins/${cleanUid}`);
    }
  };

  const assignStaffAuto = async (params: {
    email: string;
    name: string;
    role: StaffRole;
    uid?: string;
    password?: string;
  }): Promise<{ mode: 'uid_linked' | 'created_auth' | 'invited_auto_bind'; uid?: string }> => {
    if (!isAdmin) {
      throw new Error('Hanya Admin Sekolah yang berhak menetapkan role.');
    }
    const cleanEmail = params.email.trim().toLowerCase();
    const cleanName = params.name.trim().slice(0, 100);
    const manualUid = params.uid?.trim() || '';
    const cleanPass = params.password?.trim() || '';

    if (cleanEmail === PRIMARY_ADMIN_EMAIL) {
      throw new Error('Akun Admin Utama sudah memiliki akses admin permanen.');
    }

    if (authSource === 'spreadsheet') {
      const res = await upsertSpreadsheetStaffUser(sheetSessionTokenRef.current, {
        ...(manualUid ? { uid: manualUid } : {}),
        name: cleanName,
        email: cleanEmail,
        role: params.role,
        ...(cleanPass.length >= 6 ? { password: cleanPass } : {}),
        isActive: true,
      });
      applySheetStaffLists(res);
      return { mode: manualUid ? 'uid_linked' : 'created_auth', uid: res.uid };
    }

    const matchedStaff = fbStaffAccounts.find((s) => s.email.trim().toLowerCase() === cleanEmail);
    const matchedRequest = fbRoleRequests.find((r) => r.email.trim().toLowerCase() === cleanEmail);
    const resolvedUid = manualUid || matchedStaff?.uid || matchedRequest?.uid || '';

    if (resolvedUid) {
      await assignStaffByUid(resolvedUid, cleanEmail, cleanName, params.role, cleanPass);
      return { mode: 'uid_linked', uid: resolvedUid };
    }

    if (cleanPass.length >= 6) {
      const res = await createStaffUserByAdmin(cleanName, cleanEmail, cleanPass, params.role);
      if (res.mode === 'created_auth') {
        return { mode: 'created_auth', uid: res.uid };
      }
      if (res.mode === 'linked_existing') {
        return { mode: 'uid_linked', uid: res.uid };
      }
      return { mode: 'invited_auto_bind' };
    }

    await inviteStaffByEmail(cleanEmail, cleanName, params.role);
    return { mode: 'invited_auto_bind' };
  };

  const updateStaffAccount = async (
    uid: string,
    updates: { name: string; role: StaffRole; isActive: boolean }
  ) => {
    if (!isAdmin) {
      throw new Error('Hanya Admin Sekolah yang berhak mengubah role.');
    }
    if (uid === user?.uid) {
      throw new Error('Anda tidak dapat mengubah role atau menonaktifkan akun Anda sendiri.');
    }
    const target = staffAccounts.find((s) => s.uid === uid);
    if (target?.email === PRIMARY_ADMIN_EMAIL) {
      throw new Error('Akun Admin Utama tidak dapat diubah role atau dinonaktifkan.');
    }
    if (
      target?.role === 'admin' &&
      (updates.role !== 'admin' || !updates.isActive) &&
      !isPrimaryAdmin
    ) {
      throw new Error('Hanya Admin Utama yang dapat menurunkan atau menonaktifkan Admin lain.');
    }

    if (authSource === 'spreadsheet') {
      const res = await updateSpreadsheetStaffUser(sheetSessionTokenRef.current, {
        uid,
        email: target?.email,
        name: updates.name.trim().slice(0, 100),
        role: updates.role,
        isActive: updates.isActive,
      });
      applySheetStaffLists(res);
      return;
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login sebagai Admin Sekolah terlebih dahulu.');
    }
    try {
      const cleanName = updates.name.trim().slice(0, 100);
      await updateDoc(doc(db, 'admins', uid), {
        name: cleanName,
        role: updates.role,
        isActive: updates.isActive,
        assignedBy: auth.currentUser.uid,
        updatedAt: serverTimestamp(),
      });
      const nextAccounts = fbStaffAccounts.map((s) =>
        s.uid === uid
          ? { ...s, name: cleanName, role: updates.role, isActive: updates.isActive }
          : s
      );
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(nextAccounts, fbRoleInvites, fbRoleRequests),
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, `admins/${uid}`);
    }
  };

  const updateStaffCredential = async (
    uid: string,
    email: string,
    initialPassword: string
  ) => {
    if (!isAdmin) {
      throw new Error('Hanya Admin Sekolah yang berhak menyimpan catatan sandi.');
    }
    if (initialPassword.trim().length < 6) {
      throw new Error('Sandi minimal 6 karakter.');
    }
    const cleanPass = initialPassword.trim().slice(0, 128);

    if (authSource === 'spreadsheet') {
      const res = await updateSpreadsheetStaffUser(sheetSessionTokenRef.current, {
        uid,
        email: email.trim().toLowerCase(),
        password: cleanPass,
      });
      applySheetStaffLists(res);
      return;
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login sebagai Admin Sekolah terlebih dahulu.');
    }
    try {
      const credRef = doc(db, 'admin_credentials', uid);
      if (adminCredentials[uid]) {
        await updateDoc(credRef, {
          initialPassword: cleanPass,
          updatedBy: auth.currentUser.uid,
          updatedAt: serverTimestamp(),
        });
      } else {
        await setDoc(credRef, {
          email: email.trim().toLowerCase(),
          initialPassword: cleanPass,
          updatedBy: auth.currentUser.uid,
          updatedAt: serverTimestamp(),
        });
      }
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(fbStaffAccounts, fbRoleInvites, fbRoleRequests, {
          [email.trim().toLowerCase()]: cleanPass,
        }),
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, `admin_credentials/${uid}`);
    }
  };

  const deleteStaffCredential = async (uid: string) => {
    if (!isAdmin) {
      throw new Error('Hanya Admin Sekolah yang berhak menghapus catatan sandi.');
    }
    if (authSource === 'spreadsheet') return;
    try {
      await deleteDoc(doc(db, 'admin_credentials', uid));
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `admin_credentials/${uid}`);
    }
  };

  const removeStaffAccount = async (uid: string, email?: string) => {
    if (!isAdmin) {
      throw new Error('Hanya Admin Sekolah yang berhak menghapus user.');
    }
    if (uid === user?.uid) {
      throw new Error('Anda tidak dapat menghapus akun Anda sendiri.');
    }
    const target = staffAccounts.find((s) => s.uid === uid);
    const targetEmail = (email || target?.email || '').trim().toLowerCase();
    if (targetEmail === PRIMARY_ADMIN_EMAIL) {
      throw new Error('Akun Admin Utama dilindungi dan tidak dapat dihapus.');
    }
    if (target?.role === 'admin' && !isPrimaryAdmin) {
      throw new Error('Hanya Admin Utama yang dapat menghapus pengguna dengan role Admin.');
    }

    if (authSource === 'spreadsheet') {
      const res = await deleteSpreadsheetStaffUser(sheetSessionTokenRef.current, {
        uid,
        email: targetEmail,
      });
      applySheetStaffLists(res);
      return;
    }

    try {
      const batch = writeBatch(db);
      batch.delete(doc(db, 'admins', uid));
      batch.delete(doc(db, 'admin_credentials', uid));
      batch.delete(doc(db, 'role_requests', uid));
      if (targetEmail) {
        batch.delete(doc(db, 'role_invites', targetEmail));
      }
      await batch.commit();
      const nextAccounts = fbStaffAccounts.filter((s) => s.uid !== uid);
      const nextInvites = fbRoleInvites.filter((inv) => inv.email.toLowerCase() !== targetEmail);
      const nextRequests = fbRoleRequests.filter((r) => r.uid !== uid);
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(nextAccounts, nextInvites, nextRequests),
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `admins/${uid}`);
    }
  };

  const updateRoleInvite = async (email: string, name: string, role: StaffRole) => {
    if (!isAdmin) throw new Error('Akses ditolak.');
    const cleanEmail = email.trim().toLowerCase();
    const rawName = name.trim().slice(0, 100);
    const cleanName = rawName.length >= 2 ? rawName : 'Staf Sekolah';

    if (authSource === 'spreadsheet') {
      const res = await upsertSpreadsheetStaffUser(sheetSessionTokenRef.current, {
        name: cleanName,
        email: cleanEmail,
        role,
        isActive: true,
      });
      applySheetStaffLists(res);
      return;
    }

    try {
      await updateDoc(doc(db, 'role_invites', cleanEmail), {
        name: cleanName,
        role,
      });
      const nextInvites = fbRoleInvites.map((inv) =>
        inv.email.toLowerCase() === cleanEmail ? { ...inv, name: cleanName, role } : inv
      );
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(fbStaffAccounts, nextInvites, fbRoleRequests),
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, `role_invites/${cleanEmail}`);
    }
  };

  const revokeRoleInvite = async (email: string) => {
    if (!isAdmin) throw new Error('Akses ditolak.');
    const cleanEmail = email.trim().toLowerCase();

    if (authSource === 'spreadsheet') {
      const res = await deleteSpreadsheetStaffUser(sheetSessionTokenRef.current, {
        email: cleanEmail,
      });
      applySheetStaffLists(res);
      return;
    }

    try {
      await deleteDoc(doc(db, 'role_invites', cleanEmail));
      const nextInvites = fbRoleInvites.filter((inv) => inv.email.toLowerCase() !== cleanEmail);
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(fbStaffAccounts, nextInvites, fbRoleRequests),
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `role_invites/${cleanEmail}`);
    }
  };

  const approveRoleRequest = async (req: RoleRequest, role: StaffRole) => {
    if (!isAdmin) {
      throw new Error('Hanya Admin Sekolah yang dapat menyetujui akses.');
    }

    if (authSource === 'spreadsheet') {
      const res = await approveSpreadsheetRoleRequest(sheetSessionTokenRef.current, {
        uid: req.uid,
        email: req.email,
        role,
      });
      applySheetStaffLists(res);
      return;
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login sebagai Admin Sekolah terlebih dahulu.');
    }
    try {
      const batch = writeBatch(db);
      const cleanEmail = req.email.trim().toLowerCase();
      const rawName = req.name.trim().slice(0, 100);
      const cleanName = rawName.length >= 2 ? rawName : 'Staf Sekolah';
      const staffData = {
        email: cleanEmail,
        name: cleanName,
        role,
        isActive: true,
        assignedBy: auth.currentUser.uid,
      };
      const existingAcc = fbStaffAccounts.find((s) => s.uid === req.uid);
      if (existingAcc) {
        batch.update(doc(db, 'admins', req.uid), {
          name: cleanName,
          role,
          isActive: true,
          assignedBy: auth.currentUser.uid,
          updatedAt: serverTimestamp(),
        });
      } else {
        batch.set(doc(db, 'admins', req.uid), {
          ...staffData,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
      batch.update(doc(db, 'role_requests', req.uid), {
        status: 'Disetujui',
        updatedAt: serverTimestamp(),
      });
      await batch.commit();

      const nextAccounts: StaffAccount[] = [
        ...fbStaffAccounts.filter((s) => s.uid !== req.uid),
        {
          uid: req.uid,
          ...staffData,
          createdAt: existingAcc?.createdAt || new Date().toISOString(),
        },
      ];
      const nextRequests = fbRoleRequests.map((r) =>
        r.uid === req.uid ? { ...r, status: 'Disetujui' as const } : r
      );
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(nextAccounts, fbRoleInvites, nextRequests),
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, `approve_role/${req.uid}`);
    }
  };

  const rejectRoleRequest = async (uid: string) => {
    if (!isAdmin) throw new Error('Akses ditolak.');
    if (authSource === 'spreadsheet') {
      const res = await rejectSpreadsheetRoleRequest(sheetSessionTokenRef.current, uid);
      applySheetStaffLists(res);
      return;
    }
    try {
      await updateDoc(doc(db, 'role_requests', uid), {
        status: 'Ditolak',
        updatedAt: serverTimestamp(),
      });
      const nextRequests = fbRoleRequests.map((r) =>
        r.uid === uid ? { ...r, status: 'Ditolak' as const } : r
      );
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(fbStaffAccounts, fbRoleInvites, nextRequests),
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, `role_requests/${uid}`);
    }
  };

  const deleteRoleRequest = async (uid: string) => {
    if (!isAdmin) throw new Error('Akses ditolak.');
    if (authSource === 'spreadsheet') {
      const res = await deleteSpreadsheetStaffUser(sheetSessionTokenRef.current, { uid });
      applySheetStaffLists(res);
      return;
    }
    try {
      await deleteDoc(doc(db, 'role_requests', uid));
      const nextRequests = fbRoleRequests.filter((r) => r.uid !== uid);
      const authCtx = await getGasAuthContext();
      syncStaffSheetToSpreadsheet(
        buildMergedStaffRows(fbStaffAccounts, fbRoleInvites, nextRequests),
        authCtx
      ).then(captureSheetMeta);
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `role_requests/${uid}`);
    }
  };

  const seedSampleDataToFirestore = async (): Promise<number> => {
    if (!isAuthorizedStaff) {
      throw new Error('Silakan login sebagai Admin atau Staf HUMAS aktif terlebih dahulu.');
    }

    if (authSource === 'spreadsheet' || useSpreadsheetDb) {
      const authCtx = await getGasAuthContext();
      const targetMou = sheetMou.length > 0 ? sheetMou : INITIAL_MOU_PARTNERS;
      const targetGallery = sheetGallery.length > 0 ? sheetGallery : INITIAL_ACTIVITY_GALLERY;
      const targetPubs =
        sheetPublications.length > 0 ? sheetPublications : INITIAL_PUBLICATION_PROOFS;
      const targetInq = sheetInquiries.length > 0 ? sheetInquiries : INITIAL_INQUIRIES;

      const res = await syncAllToSpreadsheet(
        {
          mouPartners: targetMou,
          activityGallery: targetGallery,
          publicationProofs: targetPubs,
          partnershipInquiries: targetInq,
          ...(isAdmin
            ? { staffAccounts: buildMergedStaffRows(staffAccounts, roleInvites, roleRequests) }
            : {}),
        },
        authCtx
      );
      if (!res.ok) throw new Error(res.message);
      captureSheetMeta(res);
      await refreshSpreadsheetData(authCtx);
      return INITIAL_MOU_PARTNERS.length + INITIAL_ACTIVITY_GALLERY.length + INITIAL_PUBLICATION_PROOFS.length;
    }

    if (!auth.currentUser) {
      throw new Error('Silakan login terlebih dahulu.');
    }
    const uid = auth.currentUser.uid;
    const batch = writeBatch(db);
    let count = 0;

    if (liveMou.length === 0) {
      for (const item of INITIAL_MOU_PARTNERS) {
        const ref = doc(collection(db, 'mou_partners'));
        batch.set(ref, {
          partnerName: item.partnerName,
          category: item.category,
          mouNumber: item.mouNumber,
          scope: item.scope,
          startDate: item.startDate,
          endDate: item.endDate,
          status: item.status,
          logoDriveId: item.logoDriveId,
          logoUrl: item.logoUrl,
          pdfDriveId: item.pdfDriveId,
          pdfPreviewUrl: item.pdfPreviewUrl,
          createdBy: uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        count++;
      }
    }

    if (liveGallery.length === 0) {
      for (const gal of INITIAL_ACTIVITY_GALLERY.slice(0, 3)) {
        const ref = doc(collection(db, 'activity_gallery'));
        batch.set(ref, {
          title: gal.title,
          category: gal.category,
          eventDate: gal.eventDate,
          location: gal.location,
          description: gal.description,
          images: gal.images.map((img) => ({
            driveId: img.driveId,
            url: img.url.startsWith('/') ? `${window.location.origin}${img.url}` : img.url,
          })),
          createdBy: uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        count++;
      }
    }

    if (livePublications.length === 0) {
      for (const pub of INITIAL_PUBLICATION_PROOFS.slice(0, 2)) {
        const ref = doc(collection(db, 'publication_proofs'));
        batch.set(ref, {
          title: pub.title,
          mediaName: pub.mediaName,
          publishedDate: pub.publishedDate,
          articleUrl: pub.articleUrl,
          screenshotDriveId: pub.screenshotDriveId,
          screenshotUrl: pub.screenshotUrl.startsWith('/')
            ? `${window.location.origin}${pub.screenshotUrl}`
            : pub.screenshotUrl,
          createdBy: uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        count++;
      }
    }

    if (count > 0) {
      try {
        await batch.commit();
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, 'batch_seed');
      }
    }
    return count;
  };

  // Resolved list precedence:
  // Cloud Firestore is the primary database across public & Google-authenticated sessions.
  // Optional GAS Spreadsheet read precedence applies only if user signed into legacy Spreadsheet auth or explicitly configured custom GAS.
  const preferSpreadsheetSource =
    authSource === 'spreadsheet' || (useSpreadsheetDb && sheetDataLoaded);

  const effectiveLiveMou = useMemo(() => {
    if (preferSpreadsheetSource && sheetDataLoaded) return sheetMou;
    if (liveMou.length > 0) return liveMou;
    if (sheetMou.length > 0) return sheetMou;
    return [];
  }, [preferSpreadsheetSource, sheetDataLoaded, sheetMou, liveMou]);

  const effectiveLiveGallery = useMemo(() => {
    if (preferSpreadsheetSource && sheetDataLoaded) return sheetGallery;
    if (liveGallery.length > 0) return liveGallery;
    if (sheetGallery.length > 0) return sheetGallery;
    return [];
  }, [preferSpreadsheetSource, sheetDataLoaded, sheetGallery, liveGallery]);

  const effectiveLivePubs = useMemo(() => {
    if (preferSpreadsheetSource && sheetDataLoaded) return sheetPublications;
    if (livePublications.length > 0) return livePublications;
    if (sheetPublications.length > 0) return sheetPublications;
    return [];
  }, [preferSpreadsheetSource, sheetDataLoaded, sheetPublications, livePublications]);

  const usingFallbackMou = (loadedFlags.mou || sheetDataLoaded) && effectiveLiveMou.length === 0;
  const usingFallbackGallery =
    (loadedFlags.gallery || sheetDataLoaded) && effectiveLiveGallery.length === 0;
  const usingFallbackPublications =
    (loadedFlags.pubs || sheetDataLoaded) && effectiveLivePubs.length === 0;

  const mouList = useMemo(
    () =>
      effectiveLiveMou.length > 0
        ? effectiveLiveMou
        : INITIAL_MOU_PARTNERS.filter((item) => !dismissedDemoIds[item.id]),
    [effectiveLiveMou, dismissedDemoIds]
  );
  const galleryList = useMemo(
    () =>
      effectiveLiveGallery.length > 0
        ? effectiveLiveGallery
        : INITIAL_ACTIVITY_GALLERY.filter((item) => !dismissedDemoIds[item.id]),
    [effectiveLiveGallery, dismissedDemoIds]
  );
  const publicationList = useMemo(
    () =>
      effectiveLivePubs.length > 0
        ? effectiveLivePubs
        : INITIAL_PUBLICATION_PROOFS.filter((item) => !dismissedDemoIds[item.id]),
    [effectiveLivePubs, dismissedDemoIds]
  );
  const inquiryList = useMemo(() => {
    if (authSource === 'spreadsheet') {
      return sheetInquiries.length > 0
        ? sheetInquiries
        : INITIAL_INQUIRIES.filter((item) => !dismissedDemoIds[item.id]);
    }
    if (useSpreadsheetDb && sheetInquiries.length > 0) {
      return sheetInquiries;
    }
    if (liveInquiries.length > 0) {
      return liveInquiries;
    }
    return INITIAL_INQUIRIES.filter((item) => !dismissedDemoIds[item.id]);
  }, [authSource, useSpreadsheetDb, sheetInquiries, liveInquiries, dismissedDemoIds]);

  const loadingData =
    !sheetDataLoaded && (!loadedFlags.mou || !loadedFlags.gallery || !loadedFlags.pubs);

  const saveSpreadsheetBindingToFirestore = useCallback(
    async (params: {
      spreadsheetId: string;
      spreadsheetUrl: string;
      spreadsheetTitle: string;
      ownerEmail: string;
      syncedAt: string;
    }) => {
      const cleanOwner = params.ownerEmail.trim().toLowerCase() || PRIMARY_ADMIN_EMAIL;
      const rawTitle = (params.spreadsheetTitle || 'HumasLoka_Database_Rekap').trim().slice(0, 150);
      const safeTitle = rawTitle.length >= 2 ? rawTitle : 'HumasLoka_Database_Rekap';

      if (auth.currentUser && authSource === 'firebase') {
        await setDoc(doc(db, 'app_settings', 'spreadsheet'), {
          spreadsheetId: params.spreadsheetId,
          spreadsheetUrl: params.spreadsheetUrl,
          spreadsheetTitle: safeTitle,
          ownerEmail: cleanOwner,
          lastSyncedAt: params.syncedAt,
          updatedBy: auth.currentUser.uid,
          updatedAt: serverTimestamp(),
        });
      }

      saveStoredSpreadsheetMeta({
        spreadsheetId: params.spreadsheetId,
        spreadsheetUrl: params.spreadsheetUrl,
        spreadsheetTitle: safeTitle,
        ownerEmail: cleanOwner,
        lastSyncedAt: params.syncedAt,
      });
      setSpreadsheetId(params.spreadsheetId);
      setSpreadsheetUrl(params.spreadsheetUrl);
      setSpreadsheetTitle(safeTitle);
      setSpreadsheetOwnerEmail(cleanOwner);
      setLastSheetSyncAt(params.syncedAt);
    },
    [authSource]
  );

  const createNewSpreadsheetWithGoogle = async (
    customTitle?: string
  ): Promise<SpreadsheetSyncResult> => {
    if (!isAuthorizedStaff) {
      return {
        ok: false,
        message: 'Hanya Admin atau Staf HUMAS aktif yang dapat membuat Spreadsheet baru.',
      };
    }

    const token = getWorkspaceAccessToken();
    if (!token) {
      setHasWorkspaceToken(false);
      return {
        ok: false,
        needsWorkspaceAuth: true,
        message:
          'Izin Google Sheets & Drive belum aktif pada sesi ini. Klik "Hubungkan Google Sheets & Drive" terlebih dahulu.',
      };
    }

    setSheetSyncing(true);
    try {
      const ownerEmail = currentUserEmail || auth.currentUser?.email || PRIMARY_ADMIN_EMAIL;
      const targetTitle =
        (customTitle || '').trim().slice(0, 140) || 'HumasLoka_Database_Rekap';
      const created = await createHumasSpreadsheet(token, targetTitle);
      const synced = await syncAllToNativeSpreadsheet(token, created.spreadsheetId, {
        mouPartners: mouList,
        activityGallery: galleryList,
        publicationProofs: publicationList,
        partnershipInquiries: inquiryList,
        ...(isAdmin
          ? {
              staffRows: buildMergedStaffRows(staffAccounts, roleInvites, roleRequests).map(
                (r) => ({
                  uid: r.uid,
                  name: r.name,
                  email: r.email,
                  role: r.role,
                  statusLabel: r.statusLabel || (r.isActive ? 'Aktif' : 'Nonaktif'),
                })
              ),
            }
          : {}),
        ownerEmail,
      });

      await saveSpreadsheetBindingToFirestore({
        spreadsheetId: synced.spreadsheetId,
        spreadsheetUrl: synced.spreadsheetUrl,
        spreadsheetTitle: synced.spreadsheetTitle,
        ownerEmail,
        syncedAt: synced.syncedAt,
      });

      return {
        ok: true,
        spreadsheetId: synced.spreadsheetId,
        spreadsheetUrl: synced.spreadsheetUrl,
        syncedAt: synced.syncedAt,
        message: `Spreadsheet baru "${synced.spreadsheetTitle}" berhasil dibuat di akun ${ownerEmail} dan langsung tersinkron dengan seluruh data portal.`,
      };
    } catch (err) {
      if (err instanceof WorkspaceAuthError) {
        setHasWorkspaceToken(false);
        return {
          ok: false,
          needsWorkspaceAuth: true,
          message: err.message,
        };
      }
      return {
        ok: false,
        message:
          err instanceof Error ? err.message : 'Gagal membuat Spreadsheet baru di Google Drive.',
      };
    } finally {
      setSheetSyncing(false);
    }
  };

  const syncDatabaseToSpreadsheet = async (options?: {
    createNew?: boolean;
    title?: string;
  }): Promise<SpreadsheetSyncResult> => {
    if (!isAuthorizedStaff) {
      return {
        ok: false,
        message: 'Hanya Admin atau Staf HUMAS aktif yang dapat menyinkronkan ke Spreadsheet.',
      };
    }

    if (options?.createNew) {
      return createNewSpreadsheetWithGoogle(options.title);
    }

    if (useSpreadsheetDb || authSource === 'spreadsheet') {
      setSheetSyncing(true);
      try {
        const mergedStaff = isAdmin
          ? buildMergedStaffRows(staffAccounts, roleInvites, roleRequests)
          : undefined;
        const authCtx = await getGasAuthContext();
        const result = await syncAllToSpreadsheet(
          {
            mouPartners: mouList,
            activityGallery: galleryList,
            publicationProofs: publicationList,
            partnershipInquiries: inquiryList,
            ...(mergedStaff ? { staffAccounts: mergedStaff } : {}),
          },
          authCtx
        );
        if (result.ok) {
          captureSheetMeta({
            ...result,
            ownerEmail: currentUserEmail || PRIMARY_ADMIN_EMAIL,
          });
        }
        return result;
      } finally {
        setSheetSyncing(false);
      }
    }

    const token = getWorkspaceAccessToken();
    if (!token) {
      setHasWorkspaceToken(false);
      return {
        ok: false,
        needsWorkspaceAuth: true,
        message:
          'Izin Google Sheets & Drive belum aktif pada sesi ini. Hubungkan akun Google Anda untuk menyinkronkan Spreadsheet.',
      };
    }

    if (!spreadsheetId || foreignSpreadsheetDetected) {
      return createNewSpreadsheetWithGoogle(options?.title);
    }

    setSheetSyncing(true);
    try {
      const ownerEmail = currentUserEmail || auth.currentUser?.email || PRIMARY_ADMIN_EMAIL;
      const synced = await syncAllToNativeSpreadsheet(token, spreadsheetId, {
        mouPartners: mouList,
        activityGallery: galleryList,
        publicationProofs: publicationList,
        partnershipInquiries: inquiryList,
        ...(isAdmin
          ? {
              staffRows: buildMergedStaffRows(staffAccounts, roleInvites, roleRequests).map(
                (r) => ({
                  uid: r.uid,
                  name: r.name,
                  email: r.email,
                  role: r.role,
                  statusLabel: r.statusLabel || (r.isActive ? 'Aktif' : 'Nonaktif'),
                })
              ),
            }
          : {}),
        ownerEmail,
      });

      await saveSpreadsheetBindingToFirestore({
        spreadsheetId: synced.spreadsheetId,
        spreadsheetUrl: synced.spreadsheetUrl,
        spreadsheetTitle: synced.spreadsheetTitle,
        ownerEmail,
        syncedAt: synced.syncedAt,
      });

      return {
        ok: true,
        spreadsheetId: synced.spreadsheetId,
        spreadsheetUrl: synced.spreadsheetUrl,
        syncedAt: synced.syncedAt,
        message:
          'Seluruh database & tab 00_REKAP_DASHBOARD berhasil diperbarui pada Google Spreadsheet akun ini.',
      };
    } catch (err) {
      if (err instanceof WorkspaceAuthError) {
        setHasWorkspaceToken(false);
        return {
          ok: false,
          needsWorkspaceAuth: true,
          message: err.message,
        };
      }
      return {
        ok: false,
        message:
          err instanceof Error ? err.message : 'Gagal menyinkronkan data ke Google Spreadsheet.',
      };
    } finally {
      setSheetSyncing(false);
    }
  };

  const syncAllStaffToSpreadsheet = async (): Promise<boolean> => {
    if (!isAdmin) return false;
    if (useSpreadsheetDb || authSource === 'spreadsheet') {
      setSheetSyncing(true);
      try {
        const authCtx = await getGasAuthContext();
        const meta = await syncStaffSheetToSpreadsheet(
          buildMergedStaffRows(staffAccounts, roleInvites, roleRequests),
          authCtx
        );
        if (meta) {
          captureSheetMeta(meta);
          return true;
        }
        return false;
      } finally {
        setSheetSyncing(false);
      }
    }

    const token = getWorkspaceAccessToken();
    if (!token || !spreadsheetId || foreignSpreadsheetDetected) return false;
    const res = await syncDatabaseToSpreadsheet();
    return res.ok;
  };

  const cleanupFirebaseForeignData = async (options: {
    removeForeignStaff: boolean;
    resetSpreadsheetBinding: boolean;
    clearLocalCache: boolean;
    clearPortalContent?: boolean;
  }): Promise<{
    removedStaff: number;
    removedInvites: number;
    removedRequests: number;
    removedContent: number;
    resetSpreadsheet: boolean;
    clearedStorage: boolean;
  }> => {
    if (!isAdmin || authSource !== 'firebase' || !auth.currentUser) {
      throw new Error(
        'Masuk dengan akun Google Admin Sekolah terlebih dahulu untuk membersihkan database Firebase.'
      );
    }
    if ((options.removeForeignStaff || options.clearPortalContent) && !isPrimaryAdmin) {
      throw new Error(
        `Hanya Admin Utama (${PRIMARY_ADMIN_EMAIL}) yang berhak menghapus data staf atau konten milik akun lain.`
      );
    }

    const currentUid = auth.currentUser.uid;
    const refsToDelete: Array<{ ref: ReturnType<typeof doc>; kind: 'staff' | 'invite' | 'request' | 'content' }> = [];

    if (options.removeForeignStaff) {
      const [adminsSnap, credsSnap, invitesSnap, requestsSnap] = await Promise.all([
        getDocs(query(collection(db, 'admins'), limit(200))),
        getDocs(query(collection(db, 'admin_credentials'), limit(200))),
        getDocs(query(collection(db, 'role_invites'), limit(200))),
        getDocs(query(collection(db, 'role_requests'), limit(200))),
      ]);

      adminsSnap.docs.forEach((d) => {
        const em = String(d.data()?.email || '').trim().toLowerCase();
        if (d.id !== currentUid && em !== PRIMARY_ADMIN_EMAIL.toLowerCase()) {
          refsToDelete.push({ ref: d.ref, kind: 'staff' });
        }
      });
      credsSnap.docs.forEach((d) => {
        const em = String(d.data()?.email || '').trim().toLowerCase();
        if (d.id !== currentUid && em !== PRIMARY_ADMIN_EMAIL.toLowerCase()) {
          refsToDelete.push({ ref: d.ref, kind: 'staff' });
        }
      });
      invitesSnap.docs.forEach((d) => {
        const em = String(d.data()?.email || d.id || '').trim().toLowerCase();
        if (em !== PRIMARY_ADMIN_EMAIL.toLowerCase()) {
          refsToDelete.push({ ref: d.ref, kind: 'invite' });
        }
      });
      requestsSnap.docs.forEach((d) => {
        const em = String(d.data()?.email || '').trim().toLowerCase();
        if (d.id !== currentUid && em !== PRIMARY_ADMIN_EMAIL.toLowerCase()) {
          refsToDelete.push({ ref: d.ref, kind: 'request' });
        }
      });
    }

    if (options.clearPortalContent) {
      const [mouSnap, galSnap, pubSnap, inqSnap] = await Promise.all([
        getDocs(query(collection(db, 'mou_partners'), limit(200))),
        getDocs(query(collection(db, 'activity_gallery'), limit(200))),
        getDocs(query(collection(db, 'publication_proofs'), limit(200))),
        getDocs(query(collection(db, 'partnership_inquiries'), limit(200))),
      ]);
      [...mouSnap.docs, ...galSnap.docs, ...pubSnap.docs, ...inqSnap.docs].forEach((d) => {
        refsToDelete.push({ ref: d.ref, kind: 'content' });
      });
    }

    let removedStaff = 0;
    let removedInvites = 0;
    let removedRequests = 0;
    let removedContent = 0;

    for (let i = 0; i < refsToDelete.length; i += 400) {
      const chunk = refsToDelete.slice(i, i + 400);
      const batch = writeBatch(db);
      chunk.forEach((item) => {
        batch.delete(item.ref);
        if (item.kind === 'staff') removedStaff++;
        else if (item.kind === 'invite') removedInvites++;
        else if (item.kind === 'request') removedRequests++;
        else removedContent++;
      });
      await batch.commit();
    }

    let resetSpreadsheet = false;
    if (options.resetSpreadsheetBinding) {
      try {
        await deleteDoc(doc(db, 'app_settings', 'spreadsheet'));
        resetSpreadsheet = true;
      } catch {
        // Ignore if doc didn't exist
      }
      clearStoredSpreadsheetMeta();
      setSpreadsheetId('');
      setSpreadsheetUrl('');
      setSpreadsheetTitle('HumasLoka_Database_Rekap');
      setSpreadsheetOwnerEmail('');
      setLastSheetSyncAt('');
    }

    let clearedStorage = false;
    if (options.clearLocalCache && typeof window !== 'undefined') {
      purgeLegacyAccountStorage();
      setCustomGasWebAppUrl('');
      clearStoredSpreadsheetMeta();
      window.localStorage.removeItem('humasloka_login_fail_count');
      window.localStorage.removeItem('humasloka_login_lockout_until');
      const remembered = window.localStorage.getItem('humasloka_remembered_email');
      if (remembered && remembered.trim().toLowerCase() !== PRIMARY_ADMIN_EMAIL.toLowerCase()) {
        window.localStorage.removeItem('humasloka_remembered_email');
      }
      setGasConfigVersion((v) => v + 1);
      refreshGasAuthStatus().catch(() => {});
      clearedStorage = true;
    }

    if (auth.currentUser) {
      await resolveUserRole(auth.currentUser);
    }

    return {
      removedStaff,
      removedInvites,
      removedRequests,
      removedContent,
      resetSpreadsheet,
      clearedStorage,
    };
  };

  if (listenerError) {
    throw listenerError;
  }

  return (
    <HumasContext.Provider
      value={{
        isDark,
        toggleDark,
        user,
        authSource,
        authReady,
        staffRole,
        isPrimaryAdmin,
        isAdmin,
        isAuthorizedStaff,
        isAccountDisabled,
        needsVerification,
        myRoleRequest,
        sessionNotice,
        clearSessionNotice,
        hasWorkspaceToken,
        connectGoogleWorkspace,
        gasAuthStatus,
        refreshGasAuthStatus,
        resetCustomGasBridge,
        sheetRefreshing,
        lastSheetRefreshAt,
        refreshSpreadsheetNow,
        loginWithEmail,
        registerWithEmail,
        loginWithGoogle,
        loginWithSpreadsheet,
        claimPrimaryAdminSpreadsheet,
        registerWithSpreadsheet,
        resendVerification,
        refreshUserStatus,
        requestPasswordReset,
        logout,
        submitRoleRequest,
        mouList,
        galleryList,
        publicationList,
        inquiryList,
        usingFallbackMou,
        usingFallbackGallery,
        usingFallbackPublications,
        loadingData,
        useSpreadsheetDb,
        firestoreConnected,
        firestoreHealth,
        firestoreIssue,
        staffAccounts,
        adminCredentials,
        roleInvites,
        roleRequests,
        uploadAssetToDrive,
        saveMouPartner,
        removeMouPartner,
        addActivityGallery,
        removeActivityGallery,
        addPublicationProof,
        removePublicationProof,
        submitPartnershipInquiry,
        updateInquiryStatus,
        removeInquiry,
        createStaffUserByAdmin,
        inviteStaffByEmail,
        assignStaffByUid,
        assignStaffAuto,
        updateStaffAccount,
        updateStaffCredential,
        deleteStaffCredential,
        removeStaffAccount,
        updateRoleInvite,
        revokeRoleInvite,
        approveRoleRequest,
        rejectRoleRequest,
        deleteRoleRequest,
        seedSampleDataToFirestore,
        cleanupFirebaseForeignData,
        spreadsheetId,
        spreadsheetUrl,
        spreadsheetTitle,
        spreadsheetOwnerEmail,
        foreignSpreadsheetDetected,
        lastSheetSyncAt,
        sheetSyncing,
        createNewSpreadsheetWithGoogle,
        syncDatabaseToSpreadsheet,
        syncAllStaffToSpreadsheet,
      }}
    >
      {children}
    </HumasContext.Provider>
  );
};

export function useHumas(): HumasContextValue {
  const ctx = useContext(HumasContext);
  if (!ctx) {
    throw new Error('useHumas harus dipanggil di dalam HumasProvider.');
  }
  return ctx;
}
