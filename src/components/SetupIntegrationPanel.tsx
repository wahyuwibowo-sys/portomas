import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  Copy,
  Database,
  ExternalLink,
  FileSpreadsheet,
  Globe,
  KeyRound,
  RefreshCw,
  ShieldAlert,
  Sparkles,
  Trash2,
} from 'lucide-react';
import { GAS_CODE_GS_TEMPLATE } from '../data/gasTemplate';
import {
  GasConnectionTestResult,
  getGasWebAppUrl,
  isGasConfigured,
  setCustomGasWebAppUrl,
  testGasConnection,
  validateGasWebAppUrl,
} from '../utils/driveUploader';
import { useHumas } from '../context/HumasContext';
import {
  PRIMARY_ADMIN_EMAIL,
  activeFirebaseConfig,
  isGoogleHostedStarterProject,
  usingEnvFirebaseOverride,
} from '../firebase';
import { ConfirmDeleteModal } from './ConfirmDeleteModal';

export const SetupIntegrationPanel: React.FC = () => {
  const {
    user,
    authSource,
    isPrimaryAdmin,
    hasWorkspaceToken,
    connectGoogleWorkspace,
    seedSampleDataToFirestore,
    cleanupFirebaseForeignData,
    resetCustomGasBridge,
    staffAccounts,
    roleInvites,
    roleRequests,
    mouList,
    galleryList,
    publicationList,
    inquiryList,
    usingFallbackMou,
    usingFallbackGallery,
    usingFallbackPublications,
    spreadsheetUrl,
    spreadsheetTitle,
    spreadsheetOwnerEmail,
    foreignSpreadsheetDetected,
    useSpreadsheetDb,
    gasAuthStatus,
    firestoreConnected,
    firestoreHealth,
  } = useHumas();

  const [gasUrlInput, setGasUrlInput] = useState(getGasWebAppUrl());
  const [gasConfigured, setGasConfigured] = useState(isGasConfigured());
  const [copiedCode, setCopiedCode] = useState(false);
  const [copiedEnv, setCopiedEnv] = useState(false);
  const [testStatus, setTestStatus] = useState<{
    type: 'idle' | 'loading' | 'ok' | 'error';
    message: string;
    hints: string[];
    checkUrl?: string;
  }>({ type: 'idle', message: '', hints: [] });
  const [seeding, setSeeding] = useState(false);
  const [seedMessage, setSeedMessage] = useState('');
  const [connectingWorkspace, setConnectingWorkspace] = useState(false);
  const [workspaceStatusMsg, setWorkspaceStatusMsg] = useState<{
    type: 'ok' | 'error';
    text: string;
  } | null>(null);

  // Firebase cleanup options & confirmation state
  const [optRemoveForeignStaff, setOptRemoveForeignStaff] = useState(true);
  const [optResetSpreadsheetBinding, setOptResetSpreadsheetBinding] = useState(
    () => foreignSpreadsheetDetected
  );
  const [optClearLocalCache, setOptClearLocalCache] = useState(true);
  const [optClearPortalContent, setOptClearPortalContent] = useState(false);
  const [confirmCleanupOpen, setConfirmCleanupOpen] = useState(false);
  const [cleaningFirebase, setCleaningFirebase] = useState(false);
  const [cleanupError, setCleanupError] = useState('');
  const [cleanupSummary, setCleanupSummary] = useState('');

  const foreignDiagnostics = useMemo(() => {
    const foreignStaffCount = staffAccounts.filter(
      (s) =>
        s.uid !== user?.uid &&
        s.email.trim().toLowerCase() !== PRIMARY_ADMIN_EMAIL.toLowerCase()
    ).length;
    const foreignInvitesCount = roleInvites.filter(
      (inv) => inv.email.trim().toLowerCase() !== PRIMARY_ADMIN_EMAIL.toLowerCase()
    ).length;
    const foreignRequestsCount = roleRequests.filter(
      (req) =>
        req.uid !== user?.uid &&
        req.email.trim().toLowerCase() !== PRIMARY_ADMIN_EMAIL.toLowerCase()
    ).length;
    const liveContentCount =
      (usingFallbackMou ? 0 : mouList.length) +
      (usingFallbackGallery ? 0 : galleryList.length) +
      (usingFallbackPublications ? 0 : publicationList.length) +
      inquiryList.filter((q) => !q.id.startsWith('demo-')).length;
    return {
      foreignStaffCount,
      foreignInvitesCount,
      foreignRequestsCount,
      liveContentCount,
    };
  }, [
    staffAccounts,
    roleInvites,
    roleRequests,
    user?.uid,
    usingFallbackMou,
    usingFallbackGallery,
    usingFallbackPublications,
    mouList.length,
    galleryList.length,
    publicationList.length,
    inquiryList,
  ]);

  const envSnippet = `# Opsional: URL Google Apps Script Web App kustom (kosongkan untuk memakai Google Sheets & Drive langsung)
VITE_GAS_WEBAPP_URL="${gasUrlInput.trim() || ''}"

# Variabel Firebase (opsional jika menggunakan firebase-applet-config.json)
VITE_FIREBASE_API_KEY="YOUR_FIREBASE_API_KEY"
VITE_FIREBASE_AUTH_DOMAIN="YOUR_PROJECT.firebaseapp.com"
VITE_FIREBASE_PROJECT_ID="YOUR_PROJECT_ID"
VITE_FIREBASE_STORAGE_BUCKET="YOUR_PROJECT.firebasestorage.app"
VITE_FIREBASE_MESSAGING_SENDER_ID="YOUR_SENDER_ID"
VITE_FIREBASE_APP_ID="YOUR_APP_ID"
VITE_FIREBASE_DATABASE_ID="(default)"`;

  const handleConnectWorkspace = async () => {
    setConnectingWorkspace(true);
    setWorkspaceStatusMsg(null);
    try {
      const ok = await connectGoogleWorkspace();
      setWorkspaceStatusMsg(
        ok
          ? {
              type: 'ok',
              text: `Izin Google Sheets & Drive aktif untuk akun ${user?.email || PRIMARY_ADMIN_EMAIL}.`,
            }
          : {
              type: 'error',
              text: 'Login Google selesai, namun izin Google Sheets & Drive tidak dicentang. Ulangi dan setujui seluruh izin akses.',
            }
      );
    } catch (err) {
      setWorkspaceStatusMsg({
        type: 'error',
        text: err instanceof Error ? err.message : 'Gagal menghubungkan Google Workspace.',
      });
    } finally {
      setConnectingWorkspace(false);
    }
  };

  const handleConfirmCleanup = async () => {
    setCleaningFirebase(true);
    setCleanupError('');
    setCleanupSummary('');
    try {
      const result = await cleanupFirebaseForeignData({
        removeForeignStaff: isPrimaryAdmin && optRemoveForeignStaff,
        resetSpreadsheetBinding: optResetSpreadsheetBinding,
        clearLocalCache: optClearLocalCache,
        clearPortalContent: isPrimaryAdmin && optClearPortalContent,
      });
      setGasUrlInput(getGasWebAppUrl());
      setGasConfigured(isGasConfigured());
      setConfirmCleanupOpen(false);
      setCleanupSummary(
        `Pembersihan selesai: ${result.removedStaff} akun staf/kredensial akun lain, ${result.removedInvites} undangan, ${result.removedRequests} permintaan akses, dan ${result.removedContent} data konten dihapus.${result.resetSpreadsheet ? ' Tautan Spreadsheet lama di Firebase diputus.' : ''}${result.clearedStorage ? ' Cache browser & URL skrip lama dibersihkan.' : ''}`
      );
    } catch (err) {
      setCleanupError(
        err instanceof Error ? err.message : 'Gagal membersihkan data Firebase.'
      );
    } finally {
      setCleaningFirebase(false);
    }
  };

  const handleSaveGasUrl = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = gasUrlInput.trim();
    if (!trimmed) {
      resetCustomGasBridge();
      setGasConfigured(isGasConfigured());
      setGasUrlInput(getGasWebAppUrl());
      setTestStatus({
        type: 'ok',
        message:
          'URL Google Apps Script kustom dihapus. Aplikasi menggunakan Cloud Firestore sebagai database utama dan Google Sheets/Drive langsung.',
        hints: [],
      });
      return;
    }

    const validation = validateGasWebAppUrl(trimmed);
    if (!validation.valid) {
      setTestStatus({
        type: 'error',
        message: validation.error || 'Format URL Web App tidak valid.',
        hints: [
          'Pastikan Anda menyalin URL hasil Deploy Web App yang berakhiran /exec, bukan URL /dev atau /edit.',
        ],
      });
      return;
    }

    setGasUrlInput(validation.normalizedUrl);
    setCustomGasWebAppUrl(validation.normalizedUrl);
    setGasConfigured(isGasConfigured());
    setTestStatus({
      type: 'ok',
      message:
        'URL Web App Google Apps Script disimpan. Klik "Uji Koneksi" untuk memverifikasi akses.',
      hints: [],
      checkUrl: validation.normalizedUrl,
    });
  };

  const handleResetGasUrl = () => {
    resetCustomGasBridge();
    setGasUrlInput('');
    setGasConfigured(false);
    setTestStatus({
      type: 'ok',
      message:
        'Koneksi Google Apps Script kustom diputus. Portal kembali berjalan penuh dengan Cloud Firestore & Google Sheets/Drive langsung atas akun Anda.',
      hints: [],
    });
  };

  const handleTestGas = async () => {
    const target = gasUrlInput.trim() || getGasWebAppUrl();
    if (!target) {
      setTestStatus({
        type: 'error',
        message: 'Masukkan URL Web App Google Apps Script terlebih dahulu.',
        hints: [],
      });
      return;
    }

    setTestStatus({
      type: 'loading',
      message: 'Menguji koneksi & izin CORS ke endpoint Google Apps Script...',
      hints: [],
    });

    const result: GasConnectionTestResult = await testGasConnection(target);
    if (result.ok) {
      setGasUrlInput(result.normalizedUrl);
      setCustomGasWebAppUrl(result.normalizedUrl);
      setGasConfigured(true);
      setTestStatus({
        type: 'ok',
        message: result.supportsAuth
          ? `${result.message} Login & Database Spreadsheet aktif.`
          : `${result.message} Catatan: Versi Code.gs ini belum mendukung Login Spreadsheet (spreadsheet_auth).`,
        hints: result.supportsAuth
          ? []
          : [
              'Salin kode terbaru pada kotak "Kode Google Apps Script" di bawah ini.',
              'Tempel ke script.google.com, lalu klik Deploy -> Manage deployments -> Edit -> New version -> Deploy.',
            ],
        checkUrl: result.normalizedUrl,
      });
    } else {
      setTestStatus({
        type: 'error',
        message: result.message,
        hints: result.hints,
        checkUrl: /^https:\/\//i.test(result.normalizedUrl) ? result.normalizedUrl : undefined,
      });
    }
  };

  const handleCopyCode = async () => {
    try {
      await navigator.clipboard.writeText(GAS_CODE_GS_TEMPLATE);
      setCopiedCode(true);
      setTimeout(() => setCopiedCode(false), 2000);
    } catch {
      // Ignore clipboard permission errors
    }
  };

  const handleCopyEnv = async () => {
    try {
      await navigator.clipboard.writeText(envSnippet);
      setCopiedEnv(true);
      setTimeout(() => setCopiedEnv(false), 2000);
    } catch {
      // Ignore clipboard permission errors
    }
  };

  const handleSeed = async () => {
    setSeeding(true);
    setSeedMessage('');
    try {
      const added = await seedSampleDataToFirestore();
      setSeedMessage(
        useSpreadsheetDb
          ? `Berhasil menyinkronkan ${added} data ke Google Spreadsheet.`
          : added > 0
            ? `Berhasil menambahkan ${added} dokumen contoh ke Cloud Firestore.`
            : 'Koleksi Firestore Anda sudah memiliki data aktif.'
      );
    } catch (err) {
      setSeedMessage(
        err instanceof Error ? err.message : 'Gagal memuat data contoh ke database.'
      );
    } finally {
      setSeeding(false);
    }
  };

  return (
    <div className="space-y-8">
      {/* 1. Pembersihan Firebase & Akun Lain */}
      <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6 space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="flex items-start gap-3">
            <div className="w-10 h-10 rounded-xl bg-sky-50 dark:bg-sky-950/40 text-[#0284C7] dark:text-sky-400 flex items-center justify-center shrink-0">
              <Sparkles className="w-5 h-5" />
            </div>
            <div>
              <h3 className="font-display text-lg font-bold text-[#0F172A] dark:text-white">
                Pembersihan Firebase &amp; Sisa Akun Lain
              </h3>
              <p className="text-xs text-slate-500 dark:text-slate-400 mt-1 leading-relaxed">
                Bersihkan data user, undangan, tautan Spreadsheet lama, dan cache dari akun sebelumnya agar Firebase berjalan stabil hanya dengan akun{' '}
                <code className="font-mono text-[#0F172A] dark:text-slate-200">{PRIMARY_ADMIN_EMAIL}</code>.
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={handleSeed}
            disabled={seeding}
            className="inline-flex items-center gap-2 px-3.5 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-semibold text-[#0F172A] dark:text-slate-100 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap cursor-pointer"
          >
            <Database className="w-4 h-4 text-[#0284C7]" />
            <span>{seeding ? 'Memuat...' : 'Muat Data Contoh ke Firestore'}</span>
          </button>
        </div>

        {seedMessage && (
          <p className="text-xs font-medium text-[#0284C7] dark:text-sky-400">{seedMessage}</p>
        )}

        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-xs">
          <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950">
            <p className="text-slate-500 dark:text-slate-400">Staf / Kredensial Lain</p>
            <p className="font-display text-xl font-bold text-[#0F172A] dark:text-white mt-0.5 tabular-nums">
              {foreignDiagnostics.foreignStaffCount}
            </p>
          </div>
          <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950">
            <p className="text-slate-500 dark:text-slate-400">Undangan / Request</p>
            <p className="font-display text-xl font-bold text-[#0F172A] dark:text-white mt-0.5 tabular-nums">
              {foreignDiagnostics.foreignInvitesCount + foreignDiagnostics.foreignRequestsCount}
            </p>
          </div>
          <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950">
            <p className="text-slate-500 dark:text-slate-400">Tautan Spreadsheet</p>
            <p
              className={`font-semibold mt-1 truncate ${
                foreignSpreadsheetDetected
                  ? 'text-amber-600 dark:text-amber-400'
                  : spreadsheetUrl
                    ? 'text-emerald-600 dark:text-emerald-400'
                    : 'text-slate-500'
              }`}
            >
              {foreignSpreadsheetDetected
                ? `Akun Lain (${spreadsheetOwnerEmail})`
                : spreadsheetUrl
                  ? 'Milik Akun Ini'
                  : 'Kosong'}
            </p>
          </div>
          <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950">
            <p className="text-slate-500 dark:text-slate-400">Jembatan GAS Kustom</p>
            <p
              className={`font-semibold mt-1 ${
                gasConfigured ? 'text-amber-600 dark:text-amber-400' : 'text-emerald-600 dark:text-emerald-400'
              }`}
            >
              {gasConfigured ? 'Terpasang' : 'Bersih (Nonaktif)'}
            </p>
          </div>
        </div>

        <div className="p-4 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 space-y-2.5 text-xs">
          <p className="font-semibold text-[#0F172A] dark:text-white">
            Pilih item yang ingin dibersihkan:
          </p>

          <label className="flex items-start gap-2.5 cursor-pointer">
            <input
              type="checkbox"
              disabled={!isPrimaryAdmin}
              checked={isPrimaryAdmin && optRemoveForeignStaff}
              onChange={(e) => setOptRemoveForeignStaff(e.target.checked)}
              className="mt-0.5 rounded border-slate-300 text-[#0284C7]"
            />
            <span className="text-slate-700 dark:text-slate-300">
              Hapus akun staf, kredensial sandi, undangan, &amp; permintaan akses selain{' '}
              <code className="font-mono">{PRIMARY_ADMIN_EMAIL}</code>
              {!isPrimaryAdmin && ' (Khusus Admin Utama)'}
            </span>
          </label>

          <label className="flex items-start gap-2.5 cursor-pointer">
            <input
              type="checkbox"
              checked={optResetSpreadsheetBinding}
              onChange={(e) => setOptResetSpreadsheetBinding(e.target.checked)}
              className="mt-0.5 rounded border-slate-300 text-[#0284C7]"
            />
            <span className="text-slate-700 dark:text-slate-300">
              Putuskan tautan Spreadsheet lama di Firestore (<code className="font-mono">/app_settings/spreadsheet</code>)
            </span>
          </label>

          <label className="flex items-start gap-2.5 cursor-pointer">
            <input
              type="checkbox"
              checked={optClearLocalCache}
              onChange={(e) => setOptClearLocalCache(e.target.checked)}
              className="mt-0.5 rounded border-slate-300 text-[#0284C7]"
            />
            <span className="text-slate-700 dark:text-slate-300">
              Bersihkan cache browser (sisa URL Apps Script, metadata sheet, &amp; email login lama)
            </span>
          </label>

          <label className="flex items-start gap-2.5 cursor-pointer">
            <input
              type="checkbox"
              disabled={!isPrimaryAdmin}
              checked={isPrimaryAdmin && optClearPortalContent}
              onChange={(e) => setOptClearPortalContent(e.target.checked)}
              className="mt-0.5 rounded border-slate-300 text-rose-600"
            />
            <span className="text-rose-700 dark:text-rose-300">
              Kosongkan juga seluruh data MoU, galeri, publikasi, &amp; inbox di Firestore ({foreignDiagnostics.liveContentCount} dokumen aktif)
              {!isPrimaryAdmin && ' (Khusus Admin Utama)'}
            </span>
          </label>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3">
          <p className="text-[11px] text-slate-500 dark:text-slate-400">
            Akun Admin Utama ({PRIMARY_ADMIN_EMAIL}) selalu dipertahankan aktif dan tidak akan terhapus.
          </p>
          <button
            type="button"
            disabled={
              authSource !== 'firebase' ||
              (!optRemoveForeignStaff &&
                !optResetSpreadsheetBinding &&
                !optClearLocalCache &&
                !optClearPortalContent)
            }
            onClick={() => {
              setCleanupError('');
              setConfirmCleanupOpen(true);
            }}
            className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-lg bg-rose-600 hover:bg-rose-700 disabled:opacity-50 text-white text-xs font-semibold cursor-pointer"
          >
            <Trash2 className="w-3.5 h-3.5" />
            <span>Bersihkan Firebase &amp; Cache Sekarang</span>
          </button>
        </div>

        {cleanupSummary && (
          <div className="p-3.5 rounded-xl border border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/70 dark:bg-emerald-950/30 text-xs text-emerald-800 dark:text-emerald-200 flex items-start gap-2">
            <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5 text-emerald-600 dark:text-emerald-400" />
            <span>{cleanupSummary}</span>
          </div>
        )}
      </div>

      {/* 2. Koneksi Google Sheets & Drive Langsung (OAuth Akun Ini) */}
      <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="flex items-start gap-3">
            <div className="w-10 h-10 rounded-xl bg-emerald-50 dark:bg-emerald-950/40 text-emerald-600 dark:text-emerald-400 flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div>
              <h3 className="font-display text-lg font-bold text-[#0F172A] dark:text-white">
                Google Sheets &amp; Google Drive Langsung (Akun Google Ini)
              </h3>
              <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                Izin Google Workspace sesi ini:{' '}
                <strong
                  className={
                    hasWorkspaceToken
                      ? 'text-emerald-600 dark:text-emerald-400'
                      : 'text-amber-600 dark:text-amber-400'
                  }
                >
                  {hasWorkspaceToken
                    ? `Terhubung (${user?.email || PRIMARY_ADMIN_EMAIL})`
                    : 'Belum Terhubung (Klik Hubungkan setelah muat ulang halaman)'}
                </strong>
              </p>
              {spreadsheetUrl && !foreignSpreadsheetDetected && (
                <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                  Spreadsheet Tertaut: <span className="font-semibold">{spreadsheetTitle}</span> (
                  <span className="font-mono">{spreadsheetOwnerEmail}</span>)
                </p>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleConnectWorkspace}
              disabled={connectingWorkspace}
              className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-lg bg-[#0F172A] dark:bg-[#0284C7] text-white text-xs font-semibold hover:opacity-90 disabled:opacity-60 cursor-pointer"
            >
              <KeyRound className="w-3.5 h-3.5" />
              <span>
                {connectingWorkspace
                  ? 'Menghubungkan...'
                  : hasWorkspaceToken
                    ? 'Segarkan Izin Google'
                    : 'Hubungkan Google Sheets & Drive'}
              </span>
            </button>
            {spreadsheetUrl && !foreignSpreadsheetDetected && (
              <a
                href={spreadsheetUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1.5 px-3.5 py-2.5 rounded-lg border border-emerald-300 dark:border-emerald-800 bg-emerald-50/70 dark:bg-emerald-950/30 text-emerald-700 dark:text-emerald-300 text-xs font-semibold hover:opacity-90"
              >
                <span>Buka Spreadsheet</span>
                <ExternalLink className="w-3.5 h-3.5" />
              </a>
            )}
          </div>
        </div>

        {workspaceStatusMsg && (
          <div
            className={`p-3.5 rounded-xl border text-xs flex items-start gap-2 ${
              workspaceStatusMsg.type === 'error'
                ? 'border-rose-200 dark:border-rose-900/60 bg-rose-50/70 dark:bg-rose-950/30 text-rose-800 dark:text-rose-200'
                : 'border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/70 dark:bg-emerald-950/30 text-emerald-800 dark:text-emerald-200'
            }`}
          >
            {workspaceStatusMsg.type === 'error' ? (
              <ShieldAlert className="w-4 h-4 shrink-0 mt-0.5" />
            ) : (
              <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5" />
            )}
            <span>{workspaceStatusMsg.text}</span>
          </div>
        )}
      </div>

      {/* 3. Endpoint Google Apps Script Configuration (Opsional) */}
      <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6">
        <div className="flex flex-wrap items-center justify-between gap-4 mb-4">
          <div className="flex items-center gap-2.5">
            <Globe className="w-5 h-5 text-[#0284C7]" />
            <div>
              <h3 className="font-display text-lg font-bold text-[#0F172A] dark:text-white">
                Jembatan Google Apps Script Web App (Opsional)
              </h3>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Status saat ini:{' '}
                <span className="font-semibold text-[#0F172A] dark:text-slate-200">
                  {gasConfigured
                    ? 'URL Kustom Tersimpan (Override Apps Script Aktif)'
                    : 'Tidak Aktif — Menggunakan Cloud Firestore & Google Workspace Langsung'}
                </span>
              </p>
              {gasConfigured && gasAuthStatus.checked && gasAuthStatus.primaryAdminEmail && (
                <p className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                  Admin Utama pada Web App:{' '}
                  <span
                    className={`font-mono font-semibold ${
                      gasAuthStatus.primaryAdminEmail.toLowerCase() ===
                      PRIMARY_ADMIN_EMAIL.toLowerCase()
                        ? 'text-emerald-600 dark:text-emerald-400'
                        : 'text-amber-600 dark:text-amber-400'
                    }`}
                  >
                    {gasAuthStatus.primaryAdminEmail}
                  </span>
                </p>
              )}
            </div>
          </div>

          {gasConfigured && (
            <button
              type="button"
              onClick={handleResetGasUrl}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg border border-rose-200 dark:border-rose-900/60 bg-rose-50/70 dark:bg-rose-950/30 text-xs font-semibold text-rose-700 dark:text-rose-300 hover:opacity-90 cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Putuskan URL GAS Kustom</span>
            </button>
          )}
        </div>

        <form onSubmit={handleSaveGasUrl} className="space-y-3">
          <label
            htmlFor="gas-url-input"
            className="block text-xs font-semibold text-slate-700 dark:text-slate-300"
          >
            URL Web App Google Apps Script (<code className="font-mono">VITE_GAS_WEBAPP_URL</code>) — kosongkan jika memakai integrasi Google Sheets &amp; Drive langsung
          </label>
          <div className="flex flex-col sm:flex-row gap-3">
            <input
              id="gas-url-input"
              type="text"
              inputMode="url"
              value={gasUrlInput}
              onChange={(e) => setGasUrlInput(e.target.value)}
              placeholder="Kosong (rekomendasi) atau https://script.google.com/macros/s/AKfycb.../exec"
              className="flex-1 px-3.5 py-2.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 text-sm font-mono text-[#0F172A] dark:text-white focus:outline-none focus:border-[#0284C7]"
            />
            <button
              type="submit"
              className="px-4 py-2.5 rounded-lg bg-[#0F172A] dark:bg-[#0284C7] text-white text-xs font-semibold hover:opacity-90 whitespace-nowrap cursor-pointer"
            >
              Simpan URL
            </button>
            <button
              type="button"
              onClick={handleTestGas}
              disabled={testStatus.type === 'loading'}
              className="inline-flex items-center justify-center gap-1.5 px-4 py-2.5 rounded-lg border border-slate-300 dark:border-slate-700 text-xs font-semibold text-[#0F172A] dark:text-slate-100 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-60 whitespace-nowrap cursor-pointer"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${testStatus.type === 'loading' ? 'animate-spin' : ''}`} />
              <span>{testStatus.type === 'loading' ? 'Menguji...' : 'Uji Koneksi'}</span>
            </button>
          </div>
        </form>

        {testStatus.message && (
          <div
            className={`mt-4 rounded-xl border p-4 text-xs ${
              testStatus.type === 'error'
                ? 'border-rose-200 dark:border-rose-900/60 bg-rose-50/70 dark:bg-rose-950/30 text-rose-800 dark:text-rose-200'
                : testStatus.type === 'ok'
                  ? 'border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/70 dark:bg-emerald-950/30 text-emerald-800 dark:text-emerald-200'
                  : 'border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-700 dark:text-slate-300'
            }`}
          >
            <div className="flex items-start gap-2.5 font-semibold">
              {testStatus.type === 'error' ? (
                <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5 text-rose-600 dark:text-rose-400" />
              ) : testStatus.type === 'ok' ? (
                <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5 text-emerald-600 dark:text-emerald-400" />
              ) : (
                <RefreshCw className="w-4 h-4 shrink-0 mt-0.5 animate-spin text-[#0284C7]" />
              )}
              <span>{testStatus.message}</span>
            </div>

            {testStatus.hints.length > 0 && (
              <ol className="mt-2.5 ml-6 space-y-1.5 list-decimal text-xs leading-relaxed opacity-95">
                {testStatus.hints.map((hint, idx) => (
                  <li key={idx}>{hint}</li>
                ))}
              </ol>
            )}

            {(testStatus.checkUrl || spreadsheetUrl) && (
              <div className="mt-3 ml-6 flex flex-wrap items-center gap-2">
                {testStatus.checkUrl && (
                  <a
                    href={testStatus.checkUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white dark:bg-slate-900 border border-current/20 font-semibold hover:opacity-85 transition"
                  >
                    <span>Cek URL di Tab Baru</span>
                    <ExternalLink className="w-3.5 h-3.5" />
                  </a>
                )}
                {spreadsheetUrl && (
                  <a
                    href={spreadsheetUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white dark:bg-slate-900 border border-current/20 font-semibold hover:opacity-85 transition"
                  >
                    <span>Buka Google Spreadsheet Rekap</span>
                    <ExternalLink className="w-3.5 h-3.5" />
                  </a>
                )}
              </div>
            )}
          </div>
        )}
      </div>

      {/* 4. Code.gs Template (Opsional) */}
      <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6">
        <div className="flex flex-wrap items-center justify-between gap-4 mb-4">
          <div>
            <h3 className="font-display text-lg font-bold text-[#0F172A] dark:text-white">
              Template Google Apps Script Opsional (<code className="font-mono">Code.gs</code>)
            </h3>
            <p className="text-xs text-slate-500 dark:text-slate-400 mt-1">
              Hanya diperlukan jika Anda ingin memakai Web App Apps Script tersendiri. Untuk penggunaan standar, tab <strong>Rekap &amp; Spreadsheet</strong> sudah terhubung langsung ke akun Google Anda.
            </p>
          </div>

          <button
            type="button"
            onClick={handleCopyCode}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-xs font-semibold text-[#0F172A] dark:text-white whitespace-nowrap cursor-pointer"
          >
            {copiedCode ? <Check className="w-4 h-4 text-emerald-600" /> : <Copy className="w-4 h-4" />}
            <span>{copiedCode ? 'Tersalin' : 'Salin Code.gs'}</span>
          </button>
        </div>

        <pre className="p-4 rounded-xl bg-slate-950 text-slate-100 text-xs font-mono overflow-x-auto max-h-96 leading-relaxed border border-slate-800">
          <code>{GAS_CODE_GS_TEMPLATE}</code>
        </pre>
      </div>

      {/* 5. .env & Firebase Auth Guide */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6">
          <div className="flex items-center justify-between gap-3 mb-4">
            <h3 className="font-display text-base font-bold text-[#0F172A] dark:text-white">
              Panduan Variabel <code className="font-mono">.env</code>
            </h3>
            <button
              type="button"
              onClick={handleCopyEnv}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-100 dark:bg-slate-800 text-xs font-semibold text-[#0F172A] dark:text-white cursor-pointer"
            >
              {copiedEnv ? <Check className="w-3.5 h-3.5 text-emerald-600" /> : <Copy className="w-3.5 h-3.5" />}
              <span>{copiedEnv ? 'Tersalin' : 'Salin .env'}</span>
            </button>
          </div>
          <pre className="p-4 rounded-xl bg-slate-950 text-slate-100 text-xs font-mono overflow-x-auto leading-relaxed border border-slate-800">
            <code>{envSnippet}</code>
          </pre>
        </div>

        <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6">
          <div className="flex items-center gap-2 mb-3">
            <KeyRound className="w-4 h-4 text-[#0284C7]" />
            <h3 className="font-display text-base font-bold text-[#0F172A] dark:text-white">
              Status Proyek Firebase &amp; Domain Deploy
            </h3>
          </div>

          <div className="mb-4 p-3 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-xs space-y-1">
            <p className="text-slate-500 dark:text-slate-400">
              Proyek Firebase Aktif:{' '}
              <strong className="font-mono text-[#0F172A] dark:text-white">
                {activeFirebaseConfig.projectId || 'Belum terpasang'}
              </strong>{' '}
              ({usingEnvFirebaseOverride ? 'Env Vercel / .env' : 'Konfigurasi Aktif AI Studio'})
            </p>
            <p className="text-slate-500 dark:text-slate-400">
              Database Firestore:{' '}
              <strong className="font-mono text-[#0F172A] dark:text-white">
                {activeFirebaseConfig.firestoreDatabaseId || '(default)'}
              </strong>
            </p>
            <p className="text-slate-500 dark:text-slate-400">
              Status Firestore:{' '}
              <strong
                className={
                  firestoreConnected
                    ? 'text-emerald-600 dark:text-emerald-400'
                    : 'text-rose-600 dark:text-rose-400'
                }
              >
                {firestoreConnected
                  ? firestoreHealth.reason === 'rules_missing'
                    ? 'Terhubung (Aturan Rules Perlu Diterapkan)'
                    : 'Terhubung Normal'
                  : firestoreHealth.message || 'Offline / Belum Dikonfigurasi'}
              </strong>
            </p>
            {isGoogleHostedStarterProject && (
              <p className="text-slate-600 dark:text-slate-300 pt-1 leading-relaxed">
                Proyek aktif terhubung dengan Login Google &amp; aturan keamanan Firestore yang sudah diterapkan.
              </p>
            )}
          </div>

          <ol className="space-y-2.5 text-xs sm:text-sm text-slate-600 dark:text-slate-300 leading-relaxed list-decimal list-inside">
            <li>
              Jika deploy di domain terpisah (misal Vercel), pastikan domain tersebut ditambahkan ke <strong>Firebase Authentication → Settings → Authorized domains</strong>.
            </li>
            <li>
              Aktifkan metode masuk <strong>Google</strong> dan/atau <strong>Email/Password</strong> pada <strong>Firebase Console → Authentication → Sign-in method</strong>.
            </li>
            <li>
              Pastikan <code className="font-mono">firestore.rules</code> tetap terpasang agar akses baca/tulis staf &amp; pengaturan Spreadsheet terlindungi.
            </li>
            <li>
              Gunakan tab <strong>Tambah &amp; Kelola User</strong> untuk menambah akun staf atau menyetujui permintaan akses menjadi <code className="font-mono">humas</code> atau <code className="font-mono">admin</code>.
            </li>
          </ol>
        </div>
      </div>

      <ConfirmDeleteModal
        isOpen={confirmCleanupOpen}
        title="Konfirmasi Pembersihan Firebase & Cache?"
        itemName={`Pembersihan Akun Selain ${PRIMARY_ADMIN_EMAIL}`}
        description="Data akun staf lain, undangan lama, tautan Spreadsheet sebelumnya, atau cache yang dipilih akan dihapus dari database Firebase & browser Anda. Akun Admin Utama tetap dipertahankan."
        loading={cleaningFirebase}
        error={cleanupError}
        confirmLabel="Ya, Bersihkan Sekarang"
        onConfirm={handleConfirmCleanup}
        onCancel={() => !cleaningFirebase && setConfirmCleanupOpen(false)}
      />
    </div>
  );
};

