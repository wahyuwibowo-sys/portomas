import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  Check,
  CheckCircle2,
  Copy,
  Eye,
  EyeOff,
  LogOut,
  RefreshCw,
  UserPlus,
  X,
} from 'lucide-react';
import { useHumas } from '../context/HumasContext';
import { GAS_CODE_GS_TEMPLATE } from '../data/gasTemplate';
import { PRIMARY_ADMIN_EMAIL } from '../firebase';
import { isGasConfigured } from '../utils/driveUploader';

interface AdminLoginModalProps {
  isOpen: boolean;
  onClose: () => void;
  onSuccess: () => void;
}

const LOCKOUT_KEY = 'humasloka_login_lockout_until';
const FAIL_COUNT_KEY = 'humasloka_login_fail_count';
const REMEMBER_EMAIL_KEY = 'humasloka_remembered_email';

function getInitials(name: string, email: string): string {
  const source = (name || email || 'HL').trim();
  const parts = source.split(/\s+/).filter(Boolean);
  if (parts.length >= 2) {
    return `${parts[0][0]}${parts[1][0]}`.toUpperCase();
  }
  return source.slice(0, 2).toUpperCase();
}

function mapGoogleAuthError(err: unknown): string {
  const code = (err as { code?: string })?.code || '';
  const msg = err instanceof Error ? err.message : String(err);

  if (code === 'auth/popup-blocked' || msg.includes('popup-blocked')) {
    return 'Jendela login Google diblokir oleh browser. Izinkan pop-up untuk situs ini lalu coba lagi.';
  }
  if (code === 'auth/popup-closed-by-user' || msg.includes('popup-closed-by-user')) {
    return 'Jendela login Google ditutup sebelum proses masuk selesai.';
  }
  if (code === 'auth/cancelled-popup-request' || msg.includes('cancelled-popup-request')) {
    return 'Permintaan popup dibatalkan karena masih ada jendela login yang terbuka. Klik sekali lagi.';
  }
  if (code === 'auth/unauthorized-domain' || msg.includes('unauthorized-domain')) {
    return 'Domain aplikasi ini belum terdaftar di Authorized Domains Firebase Auth. Tambahkan domain saat ini pada Firebase Console -> Authentication -> Settings.';
  }
  if (code === 'auth/operation-not-allowed' || msg.includes('operation-not-allowed')) {
    return 'Penyedia Login Google belum aktif pada proyek Firebase ini.';
  }
  if (code === 'auth/network-request-failed' || msg.includes('network-request-failed')) {
    return 'Koneksi internet terganggu saat menghubungi layanan Login Google.';
  }
  return msg || 'Gagal masuk dengan akun Google.';
}

function mapEmailAuthError(err: unknown, email: string): string {
  const code = (err as { code?: string })?.code || '';
  const msg = err instanceof Error ? err.message : String(err);
  const isPrimary = email.trim().toLowerCase() === PRIMARY_ADMIN_EMAIL.toLowerCase();

  if (code === 'auth/operation-not-allowed' || msg.includes('operation-not-allowed')) {
    return `Login Email & Sandi belum diaktifkan di Firebase Console. Untuk masuk sebagai Admin Utama (${PRIMARY_ADMIN_EMAIL}), silakan klik tombol "Masuk dengan Google" di atas.`;
  }
  if (
    code === 'auth/invalid-credential' ||
    code === 'auth/user-not-found' ||
    code === 'auth/wrong-password' ||
    msg.includes('invalid-credential') ||
    msg.includes('user-not-found') ||
    msg.includes('wrong-password')
  ) {
    if (isPrimary) {
      return `Akun Admin Utama (${PRIMARY_ADMIN_EMAIL}) menggunakan Login Google. Klik tombol "Masuk dengan Google" di atas untuk langsung masuk ke Panel Admin.`;
    }
    return 'Email atau kata sandi belum cocok, atau akun staf ini belum terdaftar di Firebase Auth. Coba gunakan "Masuk dengan Google" di atas.';
  }
  if (code === 'auth/email-already-in-use' || msg.includes('email-already-in-use')) {
    return 'Email ini sudah terdaftar. Silakan kembali ke tab Masuk atau klik "Masuk dengan Google".';
  }
  if (code === 'auth/weak-password' || msg.includes('weak-password')) {
    return 'Kata sandi terlalu lemah. Gunakan minimal 6 karakter.';
  }
  if (code === 'auth/invalid-email' || msg.includes('invalid-email')) {
    return 'Format alamat email tidak valid.';
  }
  if (code === 'auth/too-many-requests' || msg.includes('too-many-requests')) {
    return 'Terlalu banyak percobaan login. Tunggu beberapa saat lalu coba kembali.';
  }
  if (code === 'auth/network-request-failed' || msg.includes('network-request-failed')) {
    return 'Koneksi internet terganggu saat menghubungi server autentikasi.';
  }
  return msg || 'Email atau kata sandi belum sesuai.';
}

export const AdminLoginModal: React.FC<AdminLoginModalProps> = ({
  isOpen,
  onClose,
  onSuccess,
}) => {
  const {
    user,
    authSource,
    staffRole,
    isAuthorizedStaff,
    isAccountDisabled,
    needsVerification,
    myRoleRequest,
    sessionNotice,
    clearSessionNotice,
    gasAuthStatus,
    refreshGasAuthStatus,
    loginWithGoogle,
    loginWithEmail,
    registerWithEmail,
    loginWithSpreadsheet,
    claimPrimaryAdminSpreadsheet,
    registerWithSpreadsheet,
    resendVerification,
    refreshUserStatus,
    submitRoleRequest,
    logout,
  } = useHumas();

  const [mode, setMode] = useState<'login' | 'register'>('login');
  const [name, setName] = useState('');
  const [email, setEmail] = useState(() => {
    if (typeof window === 'undefined') return '';
    return window.localStorage.getItem(REMEMBER_EMAIL_KEY) || '';
  });
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);

  const [requestName, setRequestName] = useState('');
  const [requestNote, setRequestNote] = useState('');
  const [submittingRequest, setSubmittingRequest] = useState(false);

  const [loading, setLoading] = useState(false);
  const [googleLoading, setGoogleLoading] = useState(false);
  const [claimingPrimary, setClaimingPrimary] = useState(false);
  const [loggingOut, setLoggingOut] = useState(false);
  const [refreshingStatus, setRefreshingStatus] = useState(false);
  const [recheckingGas, setRecheckingGas] = useState(false);
  const [copiedGasCode, setCopiedGasCode] = useState(false);

  const [errorMsg, setErrorMsg] = useState('');
  const [errorKind, setErrorKind] = useState<'none' | 'primary-unclaimed' | 'gas-update-needed'>('none');
  const [infoMsg, setInfoMsg] = useState('');
  const [lockSeconds, setLockSeconds] = useState(0);

  const resolvedUserEmail = useMemo(() => {
    if (!user) return '';
    return (
      user.email ||
      user.providerData?.find((p) => Boolean(p?.email))?.email ||
      ''
    ).trim();
  }, [user]);

  useEffect(() => {
    if (!isOpen) return;
    refreshGasAuthStatus().catch(() => {});
    const syncLock = () => {
      const until = Number(window.localStorage.getItem(LOCKOUT_KEY) || '0');
      const remaining = Math.max(0, Math.ceil((until - Date.now()) / 1000));
      setLockSeconds(remaining);
    };
    syncLock();
    const timer = window.setInterval(syncLock, 1000);
    return () => window.clearInterval(timer);
  }, [isOpen, refreshGasAuthStatus]);

  useEffect(() => {
    if (!isOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isOpen, onClose]);

  const copyGasCode = useCallback(async () => {
    try {
      await navigator.clipboard.writeText(GAS_CODE_GS_TEMPLATE);
      setCopiedGasCode(true);
      setTimeout(() => setCopiedGasCode(false), 2000);
    } catch {
      // Ignore clipboard permission errors
    }
  }, []);

  if (!isOpen) return null;

  const recordFailedAttempt = () => {
    const count = Number(window.localStorage.getItem(FAIL_COUNT_KEY) || '0') + 1;
    window.localStorage.setItem(FAIL_COUNT_KEY, String(count));
    if (count >= 5) {
      const lockUntil = Date.now() + 30_000;
      window.localStorage.setItem(LOCKOUT_KEY, String(lockUntil));
      window.localStorage.setItem(FAIL_COUNT_KEY, '0');
      setLockSeconds(30);
    }
  };

  const resetFailedAttempts = () => {
    window.localStorage.removeItem(FAIL_COUNT_KEY);
    window.localStorage.removeItem(LOCKOUT_KEY);
    setLockSeconds(0);
  };

  const handleGoogleLogin = async () => {
    setErrorMsg('');
    setErrorKind('none');
    setInfoMsg('');
    clearSessionNotice();
    setGoogleLoading(true);
    try {
      const hint = email.trim() || undefined;
      const authorized = await loginWithGoogle(hint);
      resetFailedAttempts();
      if (authorized) {
        onSuccess();
        onClose();
      } else {
        setInfoMsg(
          'Akun Google berhasil masuk. Jika akun Anda belum terdaftar sebagai Admin/Staf HUMAS, silakan ajukan akses di bawah.'
        );
      }
    } catch (err) {
      setErrorMsg(mapGoogleAuthError(err));
    } finally {
      setGoogleLoading(false);
    }
  };

  const handleSpreadsheetSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (mode === 'login' && lockSeconds > 0) return;

    const cleanEmail = email.trim().toLowerCase();
    if (!cleanEmail || !password) return;

    setErrorMsg('');
    setErrorKind('none');
    setInfoMsg('');
    clearSessionNotice();
    setLoading(true);

    const gasActive = isGasConfigured();

    try {
      if (mode === 'register') {
        const cleanName = name.trim();
        if (cleanName.length < 2) {
          throw new Error('Nama lengkap minimal 2 karakter.');
        }
        if (password.length < 6) {
          throw new Error('Kata sandi minimal 6 karakter.');
        }
        if (gasActive) {
          const message = await registerWithSpreadsheet(cleanName, cleanEmail, password);
          setPassword('');
          setName('');
          setMode('login');
          setInfoMsg(message);
        } else {
          await registerWithEmail(cleanName, cleanEmail, password);
          setPassword('');
          setName('');
          setInfoMsg(
            'Akun berhasil dibuat. Periksa kotak masuk email untuk verifikasi, lalu ajukan akses ke Admin Sekolah.'
          );
        }
        return;
      }

      window.localStorage.setItem(REMEMBER_EMAIL_KEY, cleanEmail);
      const authorized = gasActive
        ? await loginWithSpreadsheet(cleanEmail, password)
        : await loginWithEmail(cleanEmail, password);
      resetFailedAttempts();
      setPassword('');
      if (authorized) {
        onSuccess();
        onClose();
      } else if (!gasActive) {
        setInfoMsg(
          'Berhasil masuk. Jika akun Anda belum terdaftar sebagai Admin atau Staf HUMAS, silakan ajukan akses di bawah.'
        );
      }
    } catch (err) {
      const code = (err as Error & { code?: string })?.code;
      if (code === 'primary_unclaimed') {
        setErrorKind('primary-unclaimed');
        setErrorMsg(
          `Sandi Admin Utama (${PRIMARY_ADMIN_EMAIL}) di Spreadsheet belum diaktifkan. Klik tombol di bawah untuk mengaktifkan sandi ini, atau masuk langsung menggunakan akun Google.`
        );
      } else if (code === 'needs_code_update') {
        setErrorKind('gas-update-needed');
        setErrorMsg(
          err instanceof Error
            ? err.message
            : 'Code.gs pada Google Apps Script perlu diperbarui untuk login Spreadsheet.'
        );
      } else {
        if (mode === 'login') recordFailedAttempt();
        setErrorMsg(
          gasActive
            ? err instanceof Error
              ? err.message
              : 'Email atau kata sandi belum sesuai.'
            : mapEmailAuthError(err, cleanEmail)
        );
      }
    } finally {
      setLoading(false);
    }
  };

  const handleActivatePrimaryAdmin = async () => {
    if (password.length < 6) {
      setErrorMsg('Kata sandi minimal 6 karakter untuk mengaktifkan Admin Utama.');
      return;
    }
    setErrorMsg('');
    setErrorKind('none');
    setInfoMsg('');
    clearSessionNotice();
    setClaimingPrimary(true);
    try {
      window.localStorage.setItem(REMEMBER_EMAIL_KEY, PRIMARY_ADMIN_EMAIL);
      await claimPrimaryAdminSpreadsheet(password);
      resetFailedAttempts();
      setPassword('');
      onSuccess();
      onClose();
    } catch (err) {
      const code = (err as Error & { code?: string })?.code;
      if (code === 'needs_code_update') setErrorKind('gas-update-needed');
      setErrorMsg(
        err instanceof Error ? err.message : 'Gagal mengaktifkan sandi Admin Utama.'
      );
    } finally {
      setClaimingPrimary(false);
    }
  };

  const handleRecheckGas = async () => {
    setRecheckingGas(true);
    setErrorMsg('');
    setErrorKind('none');
    try {
      const status = await refreshGasAuthStatus();
      if (status.supportsAuth) {
        setInfoMsg('Koneksi Data Spreadsheet siap. Silakan klik Masuk kembali.');
      } else if (status.reachable) {
        setErrorKind('gas-update-needed');
        setErrorMsg('Web App merespons, namun Code.gs masih versi lama.');
      } else {
        setErrorMsg(status.error || 'Belum dapat menghubungi endpoint Google Apps Script.');
      }
    } finally {
      setRecheckingGas(false);
    }
  };

  const handleRoleRequestSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg('');
    setInfoMsg('');
    setSubmittingRequest(true);
    try {
      await submitRoleRequest(
        requestName.trim() || user?.displayName || resolvedUserEmail.split('@')[0] || 'Staf Sekolah',
        requestNote.trim() || 'Pengajuan akses Staf HUMAS Sekolah'
      );
      setInfoMsg('Pengajuan akses Staf HUMAS berhasil dikirim ke Admin Sekolah.');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Gagal mengirim pengajuan akses.');
    } finally {
      setSubmittingRequest(false);
    }
  };

  const handleRefreshUserStatus = async () => {
    setRefreshingStatus(true);
    setErrorMsg('');
    try {
      const authorized = await refreshUserStatus();
      if (authorized) {
        onSuccess();
        onClose();
      } else {
        setInfoMsg('Status akun diperbarui. Menunggu persetujuan role dari Admin Sekolah.');
      }
    } finally {
      setRefreshingStatus(false);
    }
  };

  const handleLogout = async () => {
    setErrorMsg('');
    setInfoMsg('');
    setLoggingOut(true);
    try {
      await logout();
      setPassword('');
    } finally {
      setLoggingOut(false);
    }
  };

  const statusText = isAuthorizedStaff
    ? staffRole === 'admin'
      ? 'Admin Sekolah'
      : 'Staf HUMAS'
    : isAccountDisabled
      ? 'Akun Dinonaktifkan'
      : needsVerification
        ? 'Menunggu Verifikasi Email'
        : 'Menunggu Persetujuan Admin';

  const gasAdminMismatch = Boolean(
    isGasConfigured() &&
      gasAuthStatus.checked &&
      gasAuthStatus.primaryAdminEmail &&
      gasAuthStatus.primaryAdminEmail.toLowerCase() !== PRIMARY_ADMIN_EMAIL.toLowerCase()
  );

  const canClaimPrimaryInForm = Boolean(
    isGasConfigured() &&
      mode === 'login' &&
      gasAuthStatus.checked &&
      gasAuthStatus.supportsAuth &&
      !gasAuthStatus.primaryAdminClaimed &&
      (!gasAuthStatus.primaryAdminEmail ||
        gasAuthStatus.primaryAdminEmail.toLowerCase() === PRIMARY_ADMIN_EMAIL.toLowerCase())
  );

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Masuk HumasLoka"
      className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/75 backdrop-blur-xs"
      onClick={onClose}
    >
      <div
        className="w-full max-w-[440px] max-h-[92vh] overflow-y-auto rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6 sm:p-8 shadow-2xl"
        onClick={(e) => e.stopPropagation()}
      >
        {user ? (
          <div className="space-y-5">
            <div className="flex items-start justify-between gap-4">
              <div className="flex items-center gap-3.5 min-w-0">
                <div className="w-11 h-11 rounded-full bg-[#0F172A] dark:bg-[#0284C7] text-white font-display font-bold text-sm flex items-center justify-center shrink-0">
                  {getInitials(user.displayName || '', resolvedUserEmail)}
                </div>
                <div className="min-w-0">
                  <h2 className="font-display text-lg font-bold text-[#0F172A] dark:text-white leading-snug truncate">
                    {user.displayName || resolvedUserEmail.split('@')[0] || 'Pengguna'}
                  </h2>
                  <p className="text-xs text-slate-500 dark:text-slate-400 truncate">
                    {resolvedUserEmail}
                  </p>
                  <p className="text-xs font-medium text-[#0284C7] dark:text-sky-400 mt-0.5">
                    {statusText} · {authSource === 'spreadsheet' ? 'Akun Spreadsheet' : 'Akun Google'}
                  </p>
                </div>
              </div>

              <button
                type="button"
                onClick={onClose}
                aria-label="Tutup"
                className="p-2 rounded-lg text-slate-400 hover:text-slate-900 dark:hover:text-white hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0 transition-colors"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {isAccountDisabled && (
              <div className="p-3.5 rounded-xl border border-rose-200 dark:border-rose-900/60 bg-rose-50 dark:bg-rose-950/30 text-xs text-rose-700 dark:text-rose-300 leading-relaxed">
                Akun ini sedang dinonaktifkan oleh Admin Sekolah.
              </div>
            )}

            {!isAuthorizedStaff && !isAccountDisabled && needsVerification && (
              <div className="p-3.5 rounded-xl border border-amber-200 dark:border-amber-900/60 bg-amber-50 dark:bg-amber-950/30 text-xs text-amber-800 dark:text-amber-200 space-y-2.5 leading-relaxed">
                <p>Email akun Anda belum terverifikasi. Buka kotak masuk email lalu klik tautan verifikasi.</p>
                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={() => resendVerification().then(() => setInfoMsg('Email verifikasi telah dikirim ulang.'))}
                    className="px-3 py-1.5 rounded-lg bg-amber-600 text-white font-semibold cursor-pointer"
                  >
                    Kirim Ulang Verifikasi
                  </button>
                  <button
                    type="button"
                    disabled={refreshingStatus}
                    onClick={handleRefreshUserStatus}
                    className="px-3 py-1.5 rounded-lg bg-white dark:bg-slate-900 border border-amber-300 dark:border-amber-800 font-semibold cursor-pointer"
                  >
                    {refreshingStatus ? 'Memeriksa...' : 'Sudah Verifikasi'}
                  </button>
                </div>
              </div>
            )}

            {!isAuthorizedStaff && !isAccountDisabled && !needsVerification && (
              <div className="space-y-3">
                {myRoleRequest ? (
                  <div className="p-3.5 rounded-xl border border-sky-200 dark:border-sky-900/60 bg-sky-50 dark:bg-sky-950/30 text-xs text-slate-700 dark:text-slate-200 space-y-2 leading-relaxed">
                    <p>
                      Status Pengajuan Akses: <strong>{myRoleRequest.status}</strong>
                    </p>
                    <p className="text-slate-500 dark:text-slate-400">
                      Minta Admin Sekolah ({PRIMARY_ADMIN_EMAIL}) menyetujui akun Anda melalui menu Tambah &amp; Kelola User.
                    </p>
                    <button
                      type="button"
                      disabled={refreshingStatus}
                      onClick={handleRefreshUserStatus}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#0284C7] text-white font-semibold cursor-pointer"
                    >
                      <RefreshCw className={`w-3.5 h-3.5 ${refreshingStatus ? 'animate-spin' : ''}`} />
                      <span>{refreshingStatus ? 'Memeriksa...' : 'Cek Status Persetujuan'}</span>
                    </button>
                  </div>
                ) : (
                  <form onSubmit={handleRoleRequestSubmit} className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 space-y-3">
                    <p className="text-xs font-semibold text-[#0F172A] dark:text-white">
                      Ajukan Akses Staf HUMAS
                    </p>
                    <input
                      type="text"
                      value={requestName}
                      onChange={(e) => setRequestName(e.target.value)}
                      placeholder={user.displayName || 'Nama lengkap'}
                      className="w-full px-3 py-2 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs"
                    />
                    <input
                      type="text"
                      value={requestNote}
                      onChange={(e) => setRequestNote(e.target.value)}
                      placeholder="Catatan / jabatan di sekolah"
                      className="w-full px-3 py-2 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs"
                    />
                    <button
                      type="submit"
                      disabled={submittingRequest}
                      className="w-full py-2 px-3 rounded-lg bg-[#0284C7] text-white text-xs font-semibold cursor-pointer disabled:opacity-60"
                    >
                      {submittingRequest ? 'Mengirim...' : 'Kirim Permintaan Akses'}
                    </button>
                  </form>
                )}
              </div>
            )}

            {errorMsg && (
              <div className="p-3 rounded-xl bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-900/50 text-xs text-rose-700 dark:text-rose-300">
                {errorMsg}
              </div>
            )}

            {infoMsg && (
              <div className="p-3 rounded-xl bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-900/50 text-xs text-emerald-700 dark:text-emerald-300">
                {infoMsg}
              </div>
            )}

            <div className="flex items-center justify-between gap-3 pt-4 border-t border-slate-100 dark:border-slate-800">
              <button
                type="button"
                disabled={loggingOut}
                onClick={handleLogout}
                className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl border border-slate-200 dark:border-slate-700 text-xs font-semibold text-rose-600 dark:text-rose-400 hover:bg-rose-50 dark:hover:bg-rose-950/30 cursor-pointer disabled:opacity-60 transition-colors"
              >
                <LogOut className="w-3.5 h-3.5" />
                <span>{loggingOut ? 'Keluar...' : 'Keluar'}</span>
              </button>

              {isAuthorizedStaff && (
                <button
                  type="button"
                  onClick={() => {
                    onSuccess();
                    onClose();
                  }}
                  className="px-4 py-2.5 rounded-xl bg-[#0F172A] dark:bg-[#0284C7] text-white text-xs font-semibold hover:opacity-95 cursor-pointer transition-opacity"
                >
                  {staffRole === 'admin' ? 'Buka Panel Admin' : 'Buka Panel HUMAS'}
                </button>
              )}
            </div>
          </div>
        ) : (
          <div>
            <div className="flex items-start justify-between gap-4">
              <div>
                <p className="text-xs font-semibold text-[#0284C7] dark:text-sky-400">
                  HumasLoka · SMKN 1 Sidayu
                </p>
                <h2 className="font-display text-2xl font-bold text-[#0F172A] dark:text-white tracking-tight mt-1 text-balance">
                  {mode === 'login' ? 'Masuk ke Workspace' : 'Daftar Akun Staf'}
                </h2>
              </div>

              <button
                type="button"
                onClick={onClose}
                aria-label="Tutup"
                className="p-2 -mr-1 -mt-1 rounded-lg text-slate-400 hover:text-slate-900 dark:hover:text-white hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0 transition-colors focus-visible:outline-2 focus-visible:outline-[#0284C7]"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {mode === 'login' && (
              <div className="mt-5">
                <button
                  type="button"
                  disabled={googleLoading || loading || claimingPrimary}
                  onClick={handleGoogleLogin}
                  className="w-full py-2.5 px-4 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 hover:bg-slate-50 dark:hover:bg-slate-800/80 text-sm font-semibold text-[#0F172A] dark:text-white flex items-center justify-center gap-2.5 transition-colors cursor-pointer disabled:opacity-60"
                >
                  <svg className="w-4 h-4 shrink-0" viewBox="0 0 24 24" aria-hidden="true">
                    <path
                      fill="#EA4335"
                      d="M12 10.2v3.9h5.4c-.2 1.2-1.5 3.6-5.4 3.6-3.3 0-6-2.7-6-6s2.7-6 6-6c1.9 0 3.1.8 3.8 1.5l2.6-2.5C16.7 3.1 14.6 2 12 2 6.5 2 2 6.5 2 12s4.5 10 10 10c5.8 0 9.6-4.1 9.6-9.8 0-.7-.1-1.2-.2-2H12z"
                    />
                    <path
                      fill="#34A853"
                      d="M3.2 7.3l3.2 2.3C7.2 7.4 9.4 6 12 6c1.9 0 3.1.8 3.8 1.5l2.6-2.5C16.7 3.1 14.6 2 12 2 8.1 2 4.8 4.2 3.2 7.3z"
                    />
                    <path
                      fill="#FBBC05"
                      d="M12 22c2.6 0 4.8-.9 6.4-2.4l-3-2.5c-.8.5-1.9.9-3.4.9-3.8 0-5.1-2.4-5.4-3.6l-3.2 2.5C4.9 19.9 8.2 22 12 22z"
                    />
                    <path
                      fill="#4285F4"
                      d="M21.6 12.2c0-.7-.1-1.2-.2-2H12v3.9h5.4c-.3 1.4-1.2 2.5-2.4 3.1l3 2.5c1.8-1.6 3.6-4.1 3.6-7.5z"
                    />
                  </svg>
                  <span>{googleLoading ? 'Menghubungkan Google...' : 'Masuk dengan Google'}</span>
                </button>
                <p className="mt-1.5 text-[11px] text-center text-slate-500 dark:text-slate-400">
                  Admin Utama: <span className="font-mono">{PRIMARY_ADMIN_EMAIL}</span>
                </p>

                <div className="relative my-5">
                  <div className="absolute inset-0 flex items-center" aria-hidden="true">
                    <div className="w-full border-t border-slate-200 dark:border-slate-800" />
                  </div>
                  <div className="relative flex justify-center text-[11px] uppercase tracking-wider">
                    <span className="px-2.5 bg-white dark:bg-slate-900 text-slate-400 font-semibold">
                      {isGasConfigured() ? 'atau masuk via Spreadsheet' : 'atau masuk via Email'}
                    </span>
                  </div>
                </div>
              </div>
            )}

            {gasAdminMismatch && mode === 'login' && (
              <div className="mb-4 p-3 rounded-xl bg-amber-50 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-900/60 text-[11px] text-amber-800 dark:text-amber-200 leading-relaxed">
                Apps Script saat ini masih memakai template admin sebelumnya (
                <span className="font-mono">{gasAuthStatus.primaryAdminEmail}</span>). Klik{' '}
                <strong>Masuk dengan Google</strong> di atas untuk langsung masuk ke Panel Admin, lalu
                perbarui <code className="font-mono">Code.gs</code> di menu Pengaturan &amp; Integrasi.
              </div>
            )}

            <form onSubmit={handleSpreadsheetSubmit} className="mt-4 space-y-4">
              {mode === 'register' && (
                <div>
                  <label
                    htmlFor="login-user-name"
                    className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5"
                  >
                    Nama Lengkap
                  </label>
                  <input
                    id="login-user-name"
                    type="text"
                    required
                    value={name}
                    onChange={(e) => setName(e.target.value)}
                    placeholder="Nama Staf / Guru"
                    className="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-950 text-sm text-[#0F172A] dark:text-white placeholder:text-slate-400 focus:outline-none focus:border-[#0284C7] focus:bg-white dark:focus:bg-slate-950 transition-colors"
                  />
                </div>
              )}

              <div>
                <label
                  htmlFor="login-user-email"
                  className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5"
                >
                  Email Sekolah
                </label>
                <input
                  id="login-user-email"
                  type="email"
                  required
                  autoComplete="username"
                  value={email}
                  onChange={(e) => setEmail(e.target.value)}
                  placeholder="nama@smkn1sidayu.sch.id"
                  className="w-full px-3.5 py-2.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-950 text-sm text-[#0F172A] dark:text-white placeholder:text-slate-400 focus:outline-none focus:border-[#0284C7] focus:bg-white dark:focus:bg-slate-950 transition-colors"
                />
              </div>

              <div>
                <label
                  htmlFor="login-user-password"
                  className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5"
                >
                  Kata Sandi
                </label>
                <div className="relative">
                  <input
                    id="login-user-password"
                    type={showPassword ? 'text' : 'password'}
                    required
                    autoComplete={mode === 'login' ? 'current-password' : 'new-password'}
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    placeholder="Masukkan kata sandi"
                    className="w-full pl-3.5 pr-11 py-2.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-950 text-sm text-[#0F172A] dark:text-white placeholder:text-slate-400 focus:outline-none focus:border-[#0284C7] focus:bg-white dark:focus:bg-slate-950 transition-colors"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword((prev) => !prev)}
                    aria-label={showPassword ? 'Sembunyikan sandi' : 'Lihat sandi'}
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 p-1.5 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 cursor-pointer transition-colors"
                  >
                    {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                  </button>
                </div>
              </div>

              {mode === 'login' && lockSeconds > 0 && (
                <p className="text-xs font-medium text-amber-700 dark:text-amber-400 tabular-nums">
                  Terlalu banyak percobaan gagal. Coba lagi dalam {lockSeconds} detik.
                </p>
              )}

              <button
                type="submit"
                disabled={loading || googleLoading || claimingPrimary || (mode === 'login' && lockSeconds > 0)}
                className="w-full mt-2 py-2.5 px-4 rounded-xl bg-[#0F172A] hover:bg-[#1E293B] dark:bg-[#0284C7] dark:hover:bg-[#0369A1] disabled:opacity-60 text-white text-sm font-semibold transition-colors cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#0284C7]"
              >
                {loading
                  ? mode === 'login'
                    ? 'Memeriksa...'
                    : 'Mendaftarkan...'
                  : mode === 'login'
                    ? 'Masuk dengan Email & Sandi'
                    : 'Kirim Pendaftaran Staf'}
              </button>

              {canClaimPrimaryInForm && errorKind !== 'primary-unclaimed' && (
                <button
                  type="button"
                  disabled={claimingPrimary || password.length < 6}
                  onClick={handleActivatePrimaryAdmin}
                  className="w-full py-2 px-3 rounded-xl border border-sky-200 dark:border-sky-800 bg-sky-50/70 dark:bg-sky-950/30 text-sky-800 dark:text-sky-300 text-xs font-semibold hover:bg-sky-100 dark:hover:bg-sky-950/50 disabled:opacity-50 cursor-pointer"
                >
                  {claimingPrimary
                    ? 'Mengaktifkan...'
                    : 'Aktifkan Sandi Admin Utama (Pertama Kali)'}
                </button>
              )}
            </form>

            <div className="mt-4 text-center">
              <button
                type="button"
                onClick={() => {
                  setMode((prev) => (prev === 'login' ? 'register' : 'login'));
                  setErrorMsg('');
                  setErrorKind('none');
                  setInfoMsg('');
                }}
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#0284C7] dark:text-sky-400 hover:underline cursor-pointer"
              >
                {mode === 'login' ? (
                  <>
                    <UserPlus className="w-3.5 h-3.5" />
                    <span>Belum punya akun staf? Daftar di sini</span>
                  </>
                ) : (
                  <span>Sudah punya akun? Kembali ke halaman Masuk</span>
                )}
              </button>
            </div>

            {errorMsg && (
              <div className="mt-4 p-3.5 rounded-xl bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-900/50 text-xs text-rose-700 dark:text-rose-300 leading-relaxed space-y-2.5">
                <div className="flex items-start gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                  <span>{errorMsg}</span>
                </div>

                {errorKind === 'primary-unclaimed' && (
                  <button
                    type="button"
                    disabled={claimingPrimary}
                    onClick={handleActivatePrimaryAdmin}
                    className="w-full py-2 px-3 rounded-lg bg-[#0F172A] dark:bg-[#0284C7] text-white text-xs font-semibold hover:opacity-95 disabled:opacity-60 cursor-pointer"
                  >
                    {claimingPrimary ? 'Mengaktifkan...' : 'Aktifkan Sandi Ini & Masuk'}
                  </button>
                )}

                {errorKind === 'gas-update-needed' && (
                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={copyGasCode}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#0F172A] dark:bg-[#0284C7] text-white text-[11px] font-semibold cursor-pointer"
                    >
                      {copiedGasCode ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                      <span>{copiedGasCode ? 'Code.gs Disalin' : 'Salin Code.gs Terbaru'}</span>
                    </button>
                    <button
                      type="button"
                      disabled={recheckingGas}
                      onClick={handleRecheckGas}
                      className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-white dark:bg-slate-900 border border-rose-300 dark:border-rose-800 text-[11px] font-semibold cursor-pointer"
                    >
                      <RefreshCw className={`w-3 h-3 ${recheckingGas ? 'animate-spin' : ''}`} />
                      <span>Cek Ulang</span>
                    </button>
                  </div>
                )}
              </div>
            )}

            {infoMsg && (
              <div className="mt-4 flex items-start gap-2 p-3.5 rounded-xl bg-emerald-50 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-900/50 text-xs text-emerald-700 dark:text-emerald-300 leading-relaxed">
                <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5" />
                <span>{infoMsg}</span>
              </div>
            )}

            {sessionNotice && !errorMsg && (
              <div className="mt-4 flex items-start justify-between gap-2 p-3.5 rounded-xl bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-900/50 text-xs text-amber-800 dark:text-amber-200 leading-relaxed">
                <div className="flex items-start gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                  <span>{sessionNotice}</span>
                </div>
                <button
                  type="button"
                  onClick={clearSessionNotice}
                  aria-label="Tutup pemberitahuan"
                  className="p-0.5 rounded text-amber-600 dark:text-amber-300 hover:bg-amber-100 dark:hover:bg-amber-900/50 cursor-pointer shrink-0"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
};
