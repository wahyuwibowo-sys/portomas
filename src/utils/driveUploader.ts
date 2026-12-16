import {
  ActivityGallery,
  MouPartner,
  PartnershipInquiry,
  PublicationProof,
  RoleInvite,
  RoleRequest,
  StaffAccount,
  StaffRole,
} from '../types/humas';

import { PRIMARY_ADMIN_EMAIL, getWorkspaceAccessToken } from '../firebase';
import {
  deleteNativeDriveFile,
  uploadFileToNativeDrive,
} from './googleWorkspace';

export type DriveFileFolder = 'mou_pdf' | 'partner_logos' | 'activity_gallery' | 'publication_proofs';

export interface DriveUploadResult {
  success: boolean;
  fileId: string;
  fileName: string;
  mimeType: string;
  previewUrl: string;
  imageUrl: string;
  viewUrl?: string;
  downloadUrl?: string;
  isPubliclyShared?: boolean;
  sharingAccess?: string;
  shareWarning?: string;
  simulated?: boolean;
}

export interface GasAuthContext {
  sessionToken?: string;
  firebaseIdToken?: string;
  firebaseApiKey?: string;
}

// Kosong secara bawaan agar aplikasi tidak pernah terikat ke akun Apps Script pihak lain
export const DEFAULT_GAS_WEBAPP_URL = '';

const LEGACY_THIRD_PARTY_GAS_FRAGMENT =
  'AKfycbzt6YdZordQrKnKwhNehLVNKc5LqyyAz0EEfzXwwqNc9qwGxPztD3LLjJAAM5Ck2E9zcQ';
const GAS_STORAGE_KEY = 'humasloka_gas_webapp_url';
const GAS_DISABLED_SENTINEL = '__disabled__';
const SPREADSHEET_META_KEY = 'humasloka_spreadsheet_meta';

export interface SpreadsheetSyncMeta {
  spreadsheetId: string;
  spreadsheetUrl: string;
  spreadsheetTitle?: string;
  ownerEmail?: string;
  lastSyncedAt: string;
}

export function purgeLegacyAccountStorage(): boolean {
  if (typeof window === 'undefined') return false;
  let purged = false;
  try {
    const storedGas = window.localStorage.getItem(GAS_STORAGE_KEY);
    if (
      storedGas &&
      (storedGas.includes(LEGACY_THIRD_PARTY_GAS_FRAGMENT) || storedGas === GAS_DISABLED_SENTINEL)
    ) {
      window.localStorage.removeItem(GAS_STORAGE_KEY);
      purged = true;
    }
    const rawMeta = window.localStorage.getItem(SPREADSHEET_META_KEY);
    if (rawMeta) {
      try {
        const parsed = JSON.parse(rawMeta) as Partial<SpreadsheetSyncMeta>;
        const metaOwner = (parsed?.ownerEmail || '').trim().toLowerCase();
        if (!metaOwner || metaOwner !== PRIMARY_ADMIN_EMAIL.toLowerCase()) {
          window.localStorage.removeItem(SPREADSHEET_META_KEY);
          purged = true;
        }
      } catch {
        window.localStorage.removeItem(SPREADSHEET_META_KEY);
        purged = true;
      }
    }
  } catch {
    // Ignore storage access restrictions
  }
  return purged;
}

export function getStoredSpreadsheetMeta(): SpreadsheetSyncMeta | null {
  if (typeof window === 'undefined') return null;
  purgeLegacyAccountStorage();
  try {
    const raw = window.localStorage.getItem(SPREADSHEET_META_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as SpreadsheetSyncMeta;
    if (parsed && parsed.spreadsheetUrl) return parsed;
  } catch {
    // ignore invalid JSON
  }
  return null;
}

export function saveStoredSpreadsheetMeta(meta: SpreadsheetSyncMeta): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(SPREADSHEET_META_KEY, JSON.stringify(meta));
  } catch {
    // ignore storage quota errors
  }
}

export function clearStoredSpreadsheetMeta(): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.removeItem(SPREADSHEET_META_KEY);
  } catch {
    // ignore storage access errors
  }
}

export function getGasWebAppUrl(): string {
  const fromEnv = (import.meta.env.VITE_GAS_WEBAPP_URL as string | undefined)?.trim() || '';
  if (fromEnv && !fromEnv.includes(LEGACY_THIRD_PARTY_GAS_FRAGMENT)) return fromEnv;
  if (typeof window !== 'undefined') {
    const stored = window.localStorage.getItem(GAS_STORAGE_KEY);
    if (
      stored === GAS_DISABLED_SENTINEL ||
      (stored && stored.includes(LEGACY_THIRD_PARTY_GAS_FRAGMENT))
    ) {
      window.localStorage.removeItem(GAS_STORAGE_KEY);
    } else if (stored && stored.trim() && validateGasWebAppUrl(stored).valid) {
      return stored.trim();
    }
  }
  return DEFAULT_GAS_WEBAPP_URL;
}

export function setCustomGasWebAppUrl(url: string): void {
  if (typeof window === 'undefined') return;
  const trimmed = url.trim();
  if (trimmed) {
    window.localStorage.setItem(GAS_STORAGE_KEY, trimmed);
  } else {
    window.localStorage.removeItem(GAS_STORAGE_KEY);
  }
}

export interface GasUrlValidationResult {
  valid: boolean;
  normalizedUrl: string;
  isWorkspaceScoped: boolean;
  error?: string;
}

export type GasDiagnosticReason =
  | 'ok'
  | 'invalid_url'
  | 'cors_or_auth_blocked'
  | 'network_blocked'
  | 'unexpected_response'
  | 'http_error';

export interface GasConnectionTestResult {
  ok: boolean;
  reason: GasDiagnosticReason;
  normalizedUrl: string;
  isWorkspaceScoped: boolean;
  message: string;
  hints: string[];
  service?: string;
  features?: string[];
  supportsAuth?: boolean;
  primaryAdminEmail?: string;
  primaryAdminClaimed?: boolean;
  spreadsheetId?: string;
  spreadsheetUrl?: string;
}

const GAS_EXEC_URL_REGEX =
  /^https:\/\/script\.google\.com\/(?:a\/macros\/[^/]+\/s|macros\/s)\/[A-Za-z0-9_-]+\/exec$/i;

export function validateGasWebAppUrl(rawUrl: string): GasUrlValidationResult {
  const cleaned = rawUrl.trim().replace(/[?#].*$/, '').replace(/\/+$/, '');
  const isWorkspaceScoped = /script\.google\.com\/a\/macros\//i.test(cleaned);

  if (!cleaned) {
    return {
      valid: false,
      normalizedUrl: '',
      isWorkspaceScoped: false,
      error: 'Masukkan URL Web App Google Apps Script terlebih dahulu.',
    };
  }

  if (!/^https:\/\//i.test(cleaned)) {
    return {
      valid: false,
      normalizedUrl: cleaned,
      isWorkspaceScoped,
      error: 'URL Web App wajib menggunakan awalan https://.',
    };
  }

  if (/drive\.google\.com/i.test(cleaned)) {
    return {
      valid: false,
      normalizedUrl: cleaned,
      isWorkspaceScoped: false,
      error:
        'URL tersebut adalah tautan Google Drive, bukan URL Web App Google Apps Script. Ambil URL dari menu Deploy -> Web app di script.google.com.',
    };
  }

  if (
    /script\.google\.com\/(?:home\/projects|d\/).*(?:\/edit)?$/i.test(cleaned) ||
    /\/edit$/i.test(cleaned)
  ) {
    return {
      valid: false,
      normalizedUrl: cleaned,
      isWorkspaceScoped,
      error:
        'URL tersebut adalah tautan editor skrip (/edit). Klik "Deploy" -> "New deployment" -> pilih tipe "Web app", lalu salin URL yang berakhiran /exec.',
    };
  }

  if (/\/dev$/i.test(cleaned)) {
    return {
      valid: false,
      normalizedUrl: cleaned,
      isWorkspaceScoped,
      error:
        'URL berakhiran /dev adalah URL uji privat dan selalu diblokir browser (Failed to fetch). Gunakan URL produksi yang berakhiran /exec.',
    };
  }

  if (!GAS_EXEC_URL_REGEX.test(cleaned)) {
    return {
      valid: false,
      normalizedUrl: cleaned,
      isWorkspaceScoped,
      error:
        'Format URL Web App tidak valid. Contoh yang benar: https://script.google.com/macros/s/AKfycb.../exec',
    };
  }

  return {
    valid: true,
    normalizedUrl: cleaned,
    isWorkspaceScoped,
  };
}

export function isGasConfigured(): boolean {
  return validateGasWebAppUrl(getGasWebAppUrl()).valid;
}

export async function testGasConnection(rawUrl: string): Promise<GasConnectionTestResult> {
  const validation = validateGasWebAppUrl(rawUrl);
  if (!validation.valid) {
    return {
      ok: false,
      reason: 'invalid_url',
      normalizedUrl: validation.normalizedUrl,
      isWorkspaceScoped: validation.isWorkspaceScoped,
      message: validation.error || 'URL Web App tidak valid.',
      hints: [
        'Buka proyek Anda di script.google.com -> klik Deploy -> New deployment -> pilih Web app.',
        'Salin URL Web App yang berakhiran /exec.',
      ],
    };
  }

  const target = validation.normalizedUrl;

  try {
    const res = await fetchWithTimeout(
      target,
      {
        method: 'GET',
        redirect: 'follow',
        cache: 'no-store',
      },
      18000
    );

    if (!res.ok) {
      return {
        ok: false,
        reason: 'http_error',
        normalizedUrl: target,
        isWorkspaceScoped: validation.isWorkspaceScoped,
        message: `Endpoint merespons dengan status HTTP ${res.status}.`,
        hints: [
          'Buka ulang URL /exec di tab baru untuk memastikan skrip tidak mengalami error.',
          'Jika baru mengubah Code.gs, lakukan Deploy -> Manage deployments -> Edit -> pilih Version: New version -> Deploy.',
        ],
      };
    }

    const rawText = await res.text();
    let data: {
      status?: string;
      service?: string;
      features?: string[];
      primaryAdminEmail?: string;
      primaryAdminClaimed?: boolean;
      spreadsheetId?: string;
      spreadsheetUrl?: string;
    } | null = null;
    try {
      data = JSON.parse(rawText);
    } catch {
      return {
        ok: false,
        reason: 'unexpected_response',
        normalizedUrl: target,
        isWorkspaceScoped: validation.isWorkspaceScoped,
        message:
          'Endpoint tidak mengembalikan JSON (kemungkinan menampilkan halaman login atau halaman error Google).',
        hints: [
          'Pastikan saat Deploy Web App: Execute as = "Me" dan Who has access = "Anyone".',
          'Pastikan kode doGet() dari template Code.gs sudah ditempel dan di-deploy dengan New version.',
        ],
      };
    }

    if (data?.status === 'ready') {
      const normalizedPrimary = (data.primaryAdminEmail || '').trim().toLowerCase();
      if (
        data.spreadsheetUrl &&
        data.spreadsheetId &&
        (!normalizedPrimary || normalizedPrimary === PRIMARY_ADMIN_EMAIL.toLowerCase())
      ) {
        saveStoredSpreadsheetMeta({
          spreadsheetId: data.spreadsheetId,
          spreadsheetUrl: data.spreadsheetUrl,
          ownerEmail: normalizedPrimary || PRIMARY_ADMIN_EMAIL,
          lastSyncedAt: getStoredSpreadsheetMeta()?.lastSyncedAt || '',
        });
      }
      const features = Array.isArray(data.features) ? data.features : [];
      const supportsAuth = features.includes('spreadsheet_auth');
      return {
        ok: true,
        reason: 'ok',
        normalizedUrl: target,
        isWorkspaceScoped: validation.isWorkspaceScoped,
        service: data.service || 'HumasLoka Google Drive & Spreadsheet Bridge',
        features,
        supportsAuth,
        primaryAdminEmail: (data.primaryAdminEmail || '').trim().toLowerCase() || undefined,
        primaryAdminClaimed: Boolean(data.primaryAdminClaimed),
        spreadsheetId: data.spreadsheetId,
        spreadsheetUrl: data.spreadsheetUrl,
        message: `Terhubung: ${data.service || 'Google Apps Script Bridge'} siap menerima unggahan & sinkronisasi Spreadsheet.`,
        hints: [],
      };
    }

    return {
      ok: false,
      reason: 'unexpected_response',
      normalizedUrl: target,
      isWorkspaceScoped: validation.isWorkspaceScoped,
      message: 'Endpoint merespons JSON tetapi format tidak sesuai dengan template HumasLoka.',
      hints: [
        'Salin ulang kode Code.gs dari panel di bawah, lalu lakukan Deploy -> Manage deployments -> Edit -> New version.',
      ],
    };
  } catch (err) {
    let serverReachableOpaque = false;
    try {
      await fetch(target, {
        method: 'GET',
        mode: 'no-cors',
        cache: 'no-store',
      });
      serverReachableOpaque = true;
    } catch {
      serverReachableOpaque = false;
    }

    if (serverReachableOpaque) {
      const hints = [
        'Di editor script.google.com, buka Deploy -> Manage deployments -> Edit, lalu pastikan "Who has access" dipilih "Anyone" (bukan "Only myself" atau "Anyone within sekolah").',
        'Klik tombol "Cek URL di Tab Baru" di bawah: jika browser meminta login Google atau menolak akses, berarti Web App belum terbuka untuk publik.',
        'Jika Anda memakai akun sekolah (@guru.sma.belajar.id) dan opsi "Anyone" dikunci admin Workspace, deploy Code.gs menggunakan akun @gmail.com pribadi (akses: Anyone), lalu bagikan (Share) folder Google Drive sekolah sebagai Editor ke akun @gmail.com tersebut.',
        'Setelah menyalin/mengedit Code.gs, jalankan sekali fungsi doGet di editor Apps Script atau pilih Version: New version saat Deploy agar izin Review Permissions selesai diberikan.',
      ];

      if (validation.isWorkspaceScoped) {
        hints.unshift(
          'Terdeteksi URL domain Workspace (/a/macros/...). Sebagian domain pendidikan (seperti belajar.id) memblokir akses publik Web App dari aplikasi web eksternal.'
        );
      }

      return {
        ok: false,
        reason: 'cors_or_auth_blocked',
        normalizedUrl: target,
        isWorkspaceScoped: validation.isWorkspaceScoped,
        message:
          'Server Google Apps Script merespons, tetapi browser memblokir koneksi (CORS / Redirect ke Login Google).',
        hints,
      };
    }

    return {
      ok: false,
      reason: 'network_blocked',
      normalizedUrl: target,
      isWorkspaceScoped: validation.isWorkspaceScoped,
      message: `Gagal menjangkau server Google Apps Script (${err instanceof Error ? err.message : 'Failed to fetch'}).`,
      hints: [
        'Periksa koneksi internet Anda atau coba matikan sementara ekstensi pemblokir skrip/iklan (AdBlock/Privacy Badger) pada browser.',
        'Pastikan URL /exec disalin utuh tanpa spasi atau karakter tambahan.',
      ],
    };
  }
}

export function extractDriveFileId(urlOrId?: string | null): string {
  if (!urlOrId) return '';
  const s = String(urlOrId).trim();
  if (!s || s.startsWith('sim_')) return '';
  if (/^[a-zA-Z0-9_-]{15,128}$/.test(s)) {
    return s;
  }
  const match =
    s.match(/\/file\/d\/([a-zA-Z0-9_-]+)/) ||
    s.match(/\/d\/([a-zA-Z0-9_-]+)/) ||
    s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  return match ? match[1] : '';
}

export function getDrivePdfPreviewUrl(fileId: string): string {
  if (!fileId) return '';
  return `https://drive.google.com/file/d/${encodeURIComponent(fileId)}/preview`;
}

export function getDriveOpenUrl(driveId?: string, fallbackUrl?: string): string {
  const id = extractDriveFileId(driveId) || extractDriveFileId(fallbackUrl);
  if (id) {
    return `https://drive.google.com/file/d/${encodeURIComponent(id)}/view`;
  }
  return fallbackUrl?.trim() || '';
}

export function getDriveDownloadUrl(driveId?: string, fallbackUrl?: string): string {
  const id = extractDriveFileId(driveId) || extractDriveFileId(fallbackUrl);
  if (id) {
    return `https://drive.google.com/uc?export=download&id=${encodeURIComponent(id)}`;
  }
  return fallbackUrl?.trim() || '';
}

export function normalizeDrivePdfUrl(url?: string, driveId?: string): string {
  const id = extractDriveFileId(driveId) || extractDriveFileId(url);
  if (id) {
    return getDrivePdfPreviewUrl(id);
  }
  return url?.trim() || '';
}

export function getDriveImageViewUrl(fileId: string): string {
  if (!fileId) return '';
  return `https://drive.google.com/thumbnail?id=${encodeURIComponent(fileId)}&sz=w1600`;
}

export function getDriveImageFallbackUrls(url?: string, driveId?: string): string[] {
  const cleanUrl = (url || '').trim();
  const id = extractDriveFileId(driveId) || extractDriveFileId(cleanUrl);
  const candidates: string[] = [];

  if (id) {
    const enc = encodeURIComponent(id);
    candidates.push(
      `https://drive.google.com/thumbnail?id=${enc}&sz=w1600`,
      `https://lh3.googleusercontent.com/d/${enc}=w1600`,
      `https://drive.google.com/uc?export=view&id=${enc}`,
      `https://drive.usercontent.google.com/download?id=${enc}&export=view`
    );
  }
  if (cleanUrl && !candidates.includes(cleanUrl)) {
    // If cleanUrl was a drive.google.com/file/d/.../view page, do not put it as an <img> src
    const isDriveWebPage =
      /drive\.google\.com\/file\/d\//i.test(cleanUrl) ||
      /drive\.google\.com\/open\?/i.test(cleanUrl);
    if (!isDriveWebPage) {
      candidates.push(cleanUrl);
    }
  }
  return candidates;
}

const driveFallbackCache = new Map<string, Promise<string | null>>();

export function fetchDriveFileFallbackUrl(fileIdOrUrl?: string): Promise<string | null> {
  const fileId = extractDriveFileId(fileIdOrUrl);
  if (!fileId) return Promise.resolve(null);

  const cached = driveFallbackCache.get(fileId);
  if (cached) return cached;

  const task = (async () => {
    const gasUrl = getGasWebAppUrl();
    const validation = validateGasWebAppUrl(gasUrl);
    if (!validation.valid) return null;
    try {
      const res = await fetchWithTimeout(
        validation.normalizedUrl,
        {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'get_file', fileId }),
          redirect: 'follow',
        },
        20000
      );
      if (!res.ok) return null;
      const json = (await res.json()) as {
        status?: string;
        mimeType?: string;
        base64Data?: string;
      };
      if (json.status === 'success' && json.base64Data) {
        const mime = json.mimeType || 'application/octet-stream';
        if (typeof URL !== 'undefined' && typeof Blob !== 'undefined' && typeof atob !== 'undefined') {
          try {
            const binary = atob(json.base64Data);
            const bytes = new Uint8Array(binary.length);
            for (let i = 0; i < binary.length; i++) {
              bytes[i] = binary.charCodeAt(i);
            }
            return URL.createObjectURL(new Blob([bytes], { type: mime }));
          } catch {
            return `data:${mime};base64,${json.base64Data}`;
          }
        }
        return `data:${mime};base64,${json.base64Data}`;
      }
      return null;
    } catch {
      return null;
    }
  })();

  driveFallbackCache.set(fileId, task);
  return task;
}

export function inferMimeType(file: File): string {
  const raw = (file.type || '').trim();
  if (raw && raw !== 'application/octet-stream') return raw;
  const lower = file.name.trim().toLowerCase();
  if (lower.endsWith('.pdf')) return 'application/pdf';
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  return 'application/octet-stream';
}

async function compressImageIfNeeded(file: File): Promise<File> {
  if (typeof document === 'undefined' || typeof Image === 'undefined') return file;
  const mime = inferMimeType(file);
  const compressible = mime === 'image/jpeg' || mime === 'image/png' || mime === 'image/webp';
  // Only compress if larger than 2.2 MB so small logos/screenshots keep pixel-exact quality
  if (!compressible || file.size <= 2.2 * 1024 * 1024) {
    return file;
  }

  return new Promise<File>((resolve) => {
    const objectUrl = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      try {
        const maxDim = 2048;
        let width = img.naturalWidth || img.width;
        let height = img.naturalHeight || img.height;
        if (width > maxDim || height > maxDim) {
          const ratio = Math.min(maxDim / width, maxDim / height);
          width = Math.max(1, Math.round(width * ratio));
          height = Math.max(1, Math.round(height * ratio));
        }

        const canvas = document.createElement('canvas');
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          URL.revokeObjectURL(objectUrl);
          resolve(file);
          return;
        }
        ctx.drawImage(img, 0, 0, width, height);

        const targetMime = mime === 'image/png' ? 'image/webp' : 'image/jpeg';
        const ext = targetMime === 'image/webp' ? '.webp' : '.jpg';
        canvas.toBlob(
          (blob) => {
            URL.revokeObjectURL(objectUrl);
            if (!blob || blob.size >= file.size) {
              resolve(file);
              return;
            }
            const nextName = file.name.replace(/\.[^.]+$/, '') + ext;
            resolve(new File([blob], nextName, { type: targetMime }));
          },
          targetMime,
          0.86
        );
      } catch {
        URL.revokeObjectURL(objectUrl);
        resolve(file);
      }
    };
    img.onerror = () => {
      URL.revokeObjectURL(objectUrl);
      resolve(file);
    };
    img.src = objectUrl;
  });
}

export function fileToBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = reader.result;
      if (typeof result !== 'string') {
        reject(new Error('Gagal membaca berkas sebagai data URL.'));
        return;
      }
      const commaIndex = result.indexOf(',');
      if (commaIndex === -1) {
        reject(new Error('Format Base64 berkas tidak valid.'));
        return;
      }
      resolve(result.slice(commaIndex + 1));
    };
    reader.onerror = () => {
      reject(new Error(`Tidak dapat membaca berkas "${file.name}".`));
    };
    reader.readAsDataURL(file);
  });
}

export async function uploadFileToDrive(
  file: File,
  folder: DriveFileFolder,
  onProgress?: (percent: number, label: string) => void,
  authCtx?: GasAuthContext
): Promise<DriveUploadResult> {
  const maxBytes = 15 * 1024 * 1024;
  if (file.size > maxBytes) {
    throw new Error(`Ukuran berkas "${file.name}" melebihi batas maksimal 15 MB.`);
  }

  onProgress?.(10, `Menyiapkan ${file.name}...`);
  const preparedFile = await compressImageIfNeeded(file);
  const resolvedMime = inferMimeType(preparedFile);

  onProgress?.(20, `Memeriksa koneksi Google Drive...`);
  const gasUrl = getGasWebAppUrl();
  if (!gasUrl) {
    const workspaceToken = getWorkspaceAccessToken();
    if (!workspaceToken) {
      throw new Error(
        'Izin Google Drive belum aktif pada sesi ini. Klik tombol "Hubungkan Google Drive & Sheets" di bagian atas Dashboard, lalu ulangi unggahan.'
      );
    }
    const uploaded = await uploadFileToNativeDrive(
      workspaceToken,
      preparedFile,
      resolvedMime,
      folder,
      onProgress
    );
    return {
      success: true,
      fileId: uploaded.fileId,
      fileName: uploaded.fileName,
      mimeType: uploaded.mimeType,
      previewUrl: getDrivePdfPreviewUrl(uploaded.fileId),
      imageUrl: getDriveImageViewUrl(uploaded.fileId),
      viewUrl: getDriveOpenUrl(uploaded.fileId),
      downloadUrl: getDriveDownloadUrl(uploaded.fileId),
      isPubliclyShared: uploaded.isPubliclyShared,
      shareWarning: uploaded.shareWarning,
      simulated: false,
    };
  }

  onProgress?.(30, `Mengonversi ${preparedFile.name} ke Base64...`);
  const base64Data = await fileToBase64(preparedFile);

  const validation = validateGasWebAppUrl(gasUrl);
  if (!validation.valid) {
    throw new Error(validation.error || 'URL Web App Google Apps Script tidak valid.');
  }

  onProgress?.(45, `Mengirim ${preparedFile.name} ke Google Drive Sekolah...`);

  const payload = {
    action: 'upload',
    folder,
    fileName: preparedFile.name,
    mimeType: resolvedMime,
    base64Data,
    ...(authCtx || {}),
  };

  let response: Response;
  try {
    response = await fetchWithTimeout(
      validation.normalizedUrl,
      {
        method: 'POST',
        headers: {
          'Content-Type': 'text/plain;charset=utf-8',
        },
        body: JSON.stringify(payload),
        redirect: 'follow',
      },
      60000
    );
  } catch (err) {
    const rawMsg = err instanceof Error ? err.message : 'Koneksi jaringan terputus';
    if (/abort/i.test(rawMsg)) {
      throw new Error(
        `Unggahan "${preparedFile.name}" melebihi batas waktu koneksi. Perkecil ukuran berkas (disarankan < 8 MB) lalu coba lagi.`
      );
    }
    if (/failed to fetch|networkerror|load failed/i.test(rawMsg)) {
      throw new Error(
        'Gagal menghubungi Google Apps Script (diblokir CORS/izin akses). Buka Pengaturan & Integrasi -> pastikan deployment Web App berakhiran /exec dengan akses "Anyone".'
      );
    }
    throw new Error(`Gagal menghubungi endpoint Google Apps Script: ${rawMsg}`);
  }

  if (!response.ok) {
    throw new Error(`Server Google Apps Script mengembalikan status HTTP ${response.status}.`);
  }

  onProgress?.(85, 'Memverifikasi izin akses publik Google Drive...');

  let json: {
    status?: string;
    fileId?: string;
    fileName?: string;
    mimeType?: string;
    viewUrl?: string;
    previewUrl?: string;
    imageUrl?: string;
    downloadUrl?: string;
    isPubliclyShared?: boolean;
    sharingAccess?: string;
    shareWarning?: string;
    error?: string;
  };
  try {
    json = await response.json();
  } catch {
    throw new Error('Respons Google Apps Script bukan JSON yang valid. Pastikan Web App di-deploy dengan akses "Anyone".');
  }

  if (json.status !== 'success' || !json.fileId) {
    throw new Error(json.error || 'Google Apps Script gagal menyimpan berkas ke Google Drive.');
  }

  onProgress?.(100, 'Berhasil diunggah ke Google Drive.');

  return {
    success: true,
    fileId: json.fileId,
    fileName: json.fileName || preparedFile.name,
    mimeType: json.mimeType || resolvedMime,
    previewUrl: json.previewUrl || getDrivePdfPreviewUrl(json.fileId),
    imageUrl: getDriveImageViewUrl(json.fileId),
    viewUrl: json.viewUrl || getDriveOpenUrl(json.fileId),
    downloadUrl: json.downloadUrl || getDriveDownloadUrl(json.fileId),
    isPubliclyShared: json.isPubliclyShared !== false,
    sharingAccess: json.sharingAccess,
    shareWarning: json.shareWarning || '',
    simulated: false,
  };
}

export async function deleteDriveFile(fileId: string, authCtx?: GasAuthContext): Promise<void> {
  if (!fileId || fileId.startsWith('sim_')) return;
  const gasUrl = getGasWebAppUrl();
  if (!gasUrl) {
    const workspaceToken = getWorkspaceAccessToken();
    if (workspaceToken) {
      await deleteNativeDriveFile(workspaceToken, fileId).catch(() => {});
    }
    return;
  }

  try {
    await fetch(gasUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: 'delete', fileId, ...(authCtx || {}) }),
    });
  } catch (err) {
    console.warn('Gagal menghapus file fisik di Drive (non-blocking):', err);
  }
}

export type SpreadsheetSyncCollection =
  | 'mou_partners'
  | 'activity_gallery'
  | 'publication_proofs'
  | 'partnership_inquiries'
  | 'admins';

export interface SpreadsheetStaffRowPayload {
  uid: string;
  name: string;
  email: string;
  role: string;
  isActive?: boolean;
  statusLabel?: string;
  password?: string;
}

export interface FullSpreadsheetSyncPayload {
  mouPartners: unknown[];
  activityGallery: unknown[];
  publicationProofs: unknown[];
  partnershipInquiries: unknown[];
  staffAccounts?: SpreadsheetStaffRowPayload[];
}

export interface SpreadsheetSyncResult {
  ok: boolean;
  spreadsheetId?: string;
  spreadsheetUrl?: string;
  syncedAt?: string;
  needsCodeUpdate?: boolean;
  needsWorkspaceAuth?: boolean;
  message: string;
}

function sanitizeSheetPayload<T>(value: T): T {
  const seen = new WeakSet<object>();
  const json = JSON.stringify(value, (_key, val) => {
    if (val && typeof val === 'object') {
      if (typeof (val as { toDate?: () => Date }).toDate === 'function') {
        try {
          return (val as { toDate: () => Date }).toDate().toISOString();
        } catch {
          return '';
        }
      }
      if (seen.has(val)) return undefined;
      seen.add(val);
    }
    return val;
  });
  return json ? (JSON.parse(json) as T) : value;
}

let sheetSyncQueue: Promise<unknown> = Promise.resolve();

function enqueueSheetSync<T>(task: () => Promise<T>): Promise<T> {
  const run = sheetSyncQueue.then(task, task);
  sheetSyncQueue = run.catch(() => undefined);
  return run;
}

async function fetchWithTimeout(
  url: string,
  options: RequestInit,
  timeoutMs = 25000
): Promise<Response> {
  if (typeof AbortController === 'undefined') {
    return fetch(url, options);
  }
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, { ...options, signal: controller.signal });
  } finally {
    clearTimeout(timer);
  }
}

async function postGasJson(url: string, bodyObj: unknown, timeoutMs = 25000): Promise<Response> {
  const payloadStr = JSON.stringify(sanitizeSheetPayload(bodyObj));
  try {
    return await fetchWithTimeout(
      url,
      {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: payloadStr,
      },
      timeoutMs
    );
  } catch (err) {
    await new Promise((r) => setTimeout(r, 450));
    try {
      return await fetchWithTimeout(
        url,
        {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: payloadStr,
        },
        timeoutMs
      );
    } catch {
      throw err;
    }
  }
}

async function callGasPost<T = Record<string, unknown>>(bodyObj: unknown): Promise<T> {
  const gasUrl = getGasWebAppUrl();
  if (!gasUrl) {
    throw new Error('URL Web App Google Apps Script belum dikonfigurasi.');
  }
  const validation = validateGasWebAppUrl(gasUrl);
  if (!validation.valid) {
    throw new Error(validation.error || 'URL Web App Google Apps Script tidak valid.');
  }

  let res: Response;
  try {
    res = await postGasJson(validation.normalizedUrl, bodyObj);
  } catch (err) {
    const raw = err instanceof Error ? err.message : 'Failed to fetch';
    if (/failed to fetch|networkerror|load failed/i.test(raw)) {
      throw new Error(
        'Gagal terhubung ke Google Apps Script. Pastikan deployment Web App aktif dengan akses "Anyone".'
      );
    }
    throw new Error(`Koneksi Apps Script gagal: ${raw}`);
  }

  if (!res.ok) {
    throw new Error(`Google Apps Script mengembalikan HTTP ${res.status}.`);
  }

  let parsed: T & { status?: string; error?: string; code?: string; spreadsheetId?: string; spreadsheetUrl?: string };
  try {
    parsed = await res.json();
  } catch {
    throw new Error(
      'Respons Google Apps Script bukan JSON valid. Pastikan Code.gs terbaru sudah di-deploy dengan akses "Anyone".'
    );
  }

  if (parsed.spreadsheetId && parsed.spreadsheetUrl) {
    saveStoredSpreadsheetMeta({
      spreadsheetId: parsed.spreadsheetId,
      spreadsheetUrl: parsed.spreadsheetUrl,
      ownerEmail: PRIMARY_ADMIN_EMAIL,
      lastSyncedAt: getStoredSpreadsheetMeta()?.lastSyncedAt || '',
    });
  }

  if (parsed.status === 'error') {
    const errText = parsed.error || 'Operasi Spreadsheet gagal.';
    if (/Data Base64 berkas tidak ditemukan/i.test(errText)) {
      const upgradeErr = new Error(
        'Web App Apps Script Anda masih memakai Code.gs versi lama (belum mendukung Login Spreadsheet). Salin Code.gs terbaru lalu Deploy -> Manage deployments -> Edit -> Version: New version.'
      );
      (upgradeErr as Error & { code?: string }).code = 'needs_code_update';
      throw upgradeErr;
    }
    const err = new Error(errText);
    (err as Error & { code?: string }).code = parsed.code;
    throw err;
  }

  return parsed;
}

// ==================== SPREADSHEET AUTH & DATA APIS ====================

export interface SpreadsheetUserSession {
  uid: string;
  email: string;
  name: string;
  role: StaffRole;
  isActive: boolean;
}

export interface GasAuthStatusInfo {
  checked: boolean;
  reachable: boolean;
  supportsAuth: boolean;
  primaryAdminEmail?: string;
  primaryAdminClaimed: boolean;
  spreadsheetUrl: string;
  error?: string;
}

export async function fetchGasAuthStatus(): Promise<GasAuthStatusInfo> {
  const gasUrl = getGasWebAppUrl();
  if (!gasUrl) {
    return {
      checked: true,
      reachable: false,
      supportsAuth: false,
      primaryAdminClaimed: false,
      spreadsheetUrl: '',
      error: 'URL Google Apps Script belum diisi.',
    };
  }
  const conn = await testGasConnection(gasUrl);
  if (!conn.ok) {
    return {
      checked: true,
      reachable: false,
      supportsAuth: false,
      primaryAdminClaimed: false,
      spreadsheetUrl: getStoredSpreadsheetMeta()?.spreadsheetUrl || '',
      error: conn.message,
    };
  }
  let primaryAdminEmail = conn.primaryAdminEmail;
  let primaryAdminClaimed = Boolean(conn.primaryAdminClaimed);
  if (conn.supportsAuth && !primaryAdminEmail) {
    try {
      const authInfo = await callGasPost<{
        primaryAdminEmail?: string;
        primaryAdminClaimed?: boolean;
      }>({ action: 'auth_status' });
      if (authInfo.primaryAdminEmail) {
        primaryAdminEmail = authInfo.primaryAdminEmail.trim().toLowerCase();
      }
      if (typeof authInfo.primaryAdminClaimed === 'boolean') {
        primaryAdminClaimed = authInfo.primaryAdminClaimed;
      }
    } catch {
      // Non-blocking
    }
  }
  return {
    checked: true,
    reachable: true,
    supportsAuth: Boolean(conn.supportsAuth),
    primaryAdminEmail,
    primaryAdminClaimed,
    spreadsheetUrl: conn.spreadsheetUrl || getStoredSpreadsheetMeta()?.spreadsheetUrl || '',
  };
}

export async function loginViaSpreadsheet(
  email: string,
  password: string
): Promise<{ sessionToken: string; user: SpreadsheetUserSession; spreadsheetUrl?: string }> {
  const res = await callGasPost<{
    status: string;
    sessionToken: string;
    user: SpreadsheetUserSession;
    spreadsheetUrl?: string;
  }>({
    action: 'auth_login',
    email: email.trim().toLowerCase(),
    password,
  });
  return {
    sessionToken: res.sessionToken,
    user: res.user,
    spreadsheetUrl: res.spreadsheetUrl,
  };
}

export async function claimPrimaryAdminViaSpreadsheet(params: {
  email: string;
  password: string;
  name?: string;
}): Promise<{ sessionToken: string; user: SpreadsheetUserSession; spreadsheetUrl?: string }> {
  const res = await callGasPost<{
    status: string;
    sessionToken: string;
    user: SpreadsheetUserSession;
    spreadsheetUrl?: string;
  }>({
    action: 'auth_claim_primary',
    email: params.email.trim().toLowerCase(),
    password: params.password,
    name: params.name?.trim() || 'Admin Utama Sekolah',
  });
  return {
    sessionToken: res.sessionToken,
    user: res.user,
    spreadsheetUrl: res.spreadsheetUrl,
  };
}

export async function registerViaSpreadsheet(params: {
  name: string;
  email: string;
  password: string;
}): Promise<{ message: string; spreadsheetUrl?: string }> {
  const res = await callGasPost<{
    status: string;
    message?: string;
    spreadsheetUrl?: string;
  }>({
    action: 'auth_register',
    name: params.name.trim(),
    email: params.email.trim().toLowerCase(),
    password: params.password,
  });
  return {
    message:
      res.message ||
      'Akun berhasil dicatat ke Spreadsheet. Silakan hubungi Admin Sekolah untuk mengaktifkan role Anda.',
    spreadsheetUrl: res.spreadsheetUrl,
  };
}

export async function logoutViaSpreadsheet(sessionToken: string): Promise<void> {
  if (!sessionToken) return;
  try {
    await callGasPost({ action: 'auth_logout', sessionToken });
  } catch {
    // Non-blocking
  }
}

export interface SpreadsheetDataSnapshot {
  sessionChecked?: boolean;
  sessionValid?: boolean;
  currentUser?: SpreadsheetUserSession | null;
  mouPartners: MouPartner[];
  activityGallery: ActivityGallery[];
  publicationProofs: PublicationProof[];
  partnershipInquiries: PartnershipInquiry[];
  spreadsheetUrl?: string;
}

export async function readAllFromSpreadsheet(
  authOrToken?: GasAuthContext | string
): Promise<SpreadsheetDataSnapshot | null> {
  const gasUrl = getGasWebAppUrl();
  if (!gasUrl || !validateGasWebAppUrl(gasUrl).valid) return null;
  const authPayload: GasAuthContext =
    typeof authOrToken === 'string'
      ? authOrToken
        ? { sessionToken: authOrToken }
        : {}
      : authOrToken || {};
  try {
    const res = await callGasPost<{
      status: string;
      sessionChecked?: boolean;
      sessionValid?: boolean;
      currentUser?: SpreadsheetUserSession | null;
      mouPartners?: MouPartner[];
      activityGallery?: ActivityGallery[];
      publicationProofs?: PublicationProof[];
      partnershipInquiries?: PartnershipInquiry[];
      spreadsheetUrl?: string;
    }>({
      action: 'read_all',
      ...authPayload,
    });
    return {
      sessionChecked: Boolean(res.sessionChecked),
      sessionValid: res.sessionValid,
      currentUser: res.currentUser ?? null,
      mouPartners: Array.isArray(res.mouPartners) ? res.mouPartners : [],
      activityGallery: Array.isArray(res.activityGallery) ? res.activityGallery : [],
      publicationProofs: Array.isArray(res.publicationProofs) ? res.publicationProofs : [],
      partnershipInquiries: Array.isArray(res.partnershipInquiries) ? res.partnershipInquiries : [],
      spreadsheetUrl: res.spreadsheetUrl,
    };
  } catch {
    return null;
  }
}

export interface SpreadsheetStaffLists {
  staffAccounts: StaffAccount[];
  roleInvites: RoleInvite[];
  roleRequests: RoleRequest[];
  spreadsheetUrl?: string;
}

export async function fetchSpreadsheetStaffUsers(
  sessionToken: string
): Promise<SpreadsheetStaffLists> {
  const res = await callGasPost<{
    status: string;
    staffAccounts?: StaffAccount[];
    roleInvites?: RoleInvite[];
    roleRequests?: RoleRequest[];
    spreadsheetUrl?: string;
  }>({
    action: 'auth_list_users',
    sessionToken,
  });
  return {
    staffAccounts: Array.isArray(res.staffAccounts) ? res.staffAccounts : [],
    roleInvites: Array.isArray(res.roleInvites) ? res.roleInvites : [],
    roleRequests: Array.isArray(res.roleRequests) ? res.roleRequests : [],
    spreadsheetUrl: res.spreadsheetUrl,
  };
}

export async function upsertSpreadsheetStaffUser(
  sessionToken: string,
  payload: {
    uid?: string;
    name: string;
    email: string;
    role: StaffRole;
    password?: string;
    isActive?: boolean;
  }
): Promise<SpreadsheetStaffLists & { uid?: string }> {
  return callGasPost({
    action: 'auth_upsert_user',
    sessionToken,
    ...payload,
  });
}

export async function updateSpreadsheetStaffUser(
  sessionToken: string,
  payload: {
    uid: string;
    email?: string;
    name?: string;
    role?: StaffRole;
    isActive?: boolean;
    password?: string;
  }
): Promise<SpreadsheetStaffLists> {
  return callGasPost({
    action: 'auth_update_user',
    sessionToken,
    ...payload,
  });
}

export async function approveSpreadsheetRoleRequest(
  sessionToken: string,
  payload: { uid: string; email?: string; role: StaffRole }
): Promise<SpreadsheetStaffLists> {
  return callGasPost({
    action: 'auth_approve_request',
    sessionToken,
    ...payload,
  });
}

export async function rejectSpreadsheetRoleRequest(
  sessionToken: string,
  uid: string
): Promise<SpreadsheetStaffLists> {
  return callGasPost({
    action: 'auth_reject_request',
    sessionToken,
    uid,
  });
}

export async function deleteSpreadsheetStaffUser(
  sessionToken: string,
  payload: { uid?: string; email?: string }
): Promise<SpreadsheetStaffLists> {
  return callGasPost({
    action: 'auth_delete_user',
    sessionToken,
    ...payload,
  });
}

// ==================== SYNC & RECORD MUTATIONS ====================

export async function syncAllToSpreadsheet(
  payload: FullSpreadsheetSyncPayload,
  authCtx?: GasAuthContext
): Promise<SpreadsheetSyncResult> {
  return enqueueSheetSync(async () => {
    const gasUrl = getGasWebAppUrl();
    if (!gasUrl) {
      return {
        ok: false,
        message:
          'URL Web App Google Apps Script belum diisi. Buka tab Pengaturan & Integrasi terlebih dahulu.',
      };
    }

    const validation = validateGasWebAppUrl(gasUrl);
    if (!validation.valid) {
      return {
        ok: false,
        message: validation.error || 'URL Web App Google Apps Script tidak valid.',
      };
    }

    let response: Response;
    try {
      response = await postGasJson(validation.normalizedUrl, {
        action: 'sync_all',
        ...payload,
        ...(authCtx || {}),
      });
    } catch (err) {
      const rawMsg = err instanceof Error ? err.message : 'Failed to fetch';
      return {
        ok: false,
        message: /failed to fetch|networkerror|load failed/i.test(rawMsg)
          ? 'Gagal terhubung ke Google Apps Script (blokir CORS / akses belum "Anyone"). Cek pengaturan Web App di script.google.com.'
          : `Gagal menghubungi endpoint Google Apps Script: ${rawMsg}`,
      };
    }

    if (!response.ok) {
      return {
        ok: false,
        message: `Server Google Apps Script mengembalikan status HTTP ${response.status}.`,
      };
    }

    let json: {
      status?: string;
      spreadsheetId?: string;
      spreadsheetUrl?: string;
      syncedAt?: string;
      error?: string;
    };
    try {
      json = await response.json();
    } catch {
      return {
        ok: false,
        message:
          'Respons Google Apps Script bukan JSON valid. Pastikan kode Code.gs terbaru sudah di-deploy dengan akses "Anyone".',
      };
    }

    if (json.status !== 'success') {
      const errText = json.error || 'Gagal menyinkronkan data ke Google Spreadsheet.';
      const isOldScript = /Data Base64 berkas tidak ditemukan/i.test(errText);
      return {
        ok: false,
        needsCodeUpdate: isOldScript,
        message: isOldScript
          ? 'Endpoint Apps Script Anda masih memakai Code.gs versi lama (belum mendukung Spreadsheet Rekap). Salin ulang Code.gs terbaru di tab Pengaturan & Integrasi, jalankan cekIzinDrive, lalu Deploy -> Manage deployments -> Edit -> Version: New version.'
          : errText,
      };
    }

    const syncedAt = json.syncedAt || new Date().toISOString();
    if (json.spreadsheetUrl && json.spreadsheetId) {
      saveStoredSpreadsheetMeta({
        spreadsheetId: json.spreadsheetId,
        spreadsheetUrl: json.spreadsheetUrl,
        lastSyncedAt: syncedAt,
      });
    }

    return {
      ok: true,
      spreadsheetId: json.spreadsheetId,
      spreadsheetUrl: json.spreadsheetUrl,
      syncedAt,
      message: 'Seluruh database & sheet 00_REKAP_DASHBOARD berhasil diperbarui di Google Spreadsheet.',
    };
  });
}

export async function syncStaffSheetToSpreadsheet(
  staffRows: SpreadsheetStaffRowPayload[],
  authCtx?: GasAuthContext
): Promise<SpreadsheetSyncMeta | null> {
  return enqueueSheetSync(async () => {
    const gasUrl = getGasWebAppUrl();
    if (!gasUrl) return null;
    const validation = validateGasWebAppUrl(gasUrl);
    if (!validation.valid) return null;

    try {
      const res = await postGasJson(validation.normalizedUrl, {
        action: 'sync_staff',
        staffAccounts: staffRows,
        ...(authCtx || {}),
      });
      if (!res.ok) return null;
      const json = (await res.json()) as {
        status?: string;
        spreadsheetId?: string;
        spreadsheetUrl?: string;
        syncedAt?: string;
      };
      if (json.status === 'success' && json.spreadsheetId && json.spreadsheetUrl) {
        const meta: SpreadsheetSyncMeta = {
          spreadsheetId: json.spreadsheetId,
          spreadsheetUrl: json.spreadsheetUrl,
          lastSyncedAt: json.syncedAt || new Date().toISOString(),
        };
        saveStoredSpreadsheetMeta(meta);
        return meta;
      }
    } catch {
      // Non-blocking background sync
    }
    return null;
  });
}

export async function syncRecordToSpreadsheet(
  collection: SpreadsheetSyncCollection,
  operation: 'upsert' | 'delete',
  data: { record?: Record<string, unknown>; id?: string; isPublicSubmit?: boolean },
  authCtx?: GasAuthContext,
  throwOnError = false
): Promise<SpreadsheetSyncMeta | null> {
  return enqueueSheetSync(async () => {
    const gasUrl = getGasWebAppUrl();
    if (!gasUrl) {
      if (throwOnError) throw new Error('URL Google Apps Script belum diatur.');
      return null;
    }

    const validation = validateGasWebAppUrl(gasUrl);
    if (!validation.valid) {
      if (throwOnError) throw new Error(validation.error || 'URL Apps Script tidak valid.');
      return null;
    }

    try {
      const res = await postGasJson(
        validation.normalizedUrl,
        operation === 'upsert'
          ? {
              action: 'upsert_record',
              collection,
              record: data.record,
              ...(data.isPublicSubmit ? { isPublicSubmit: true } : {}),
              ...(authCtx || {}),
            }
          : {
              action: 'delete_record',
              collection,
              id: data.id,
              ...(authCtx || {}),
            }
      );
      if (!res.ok) {
        if (throwOnError) throw new Error(`Apps Script merespons HTTP ${res.status}.`);
        return null;
      }
      const json = (await res.json()) as {
        status?: string;
        error?: string;
        spreadsheetId?: string;
        spreadsheetUrl?: string;
        syncedAt?: string;
      };
      if (json.status !== 'success') {
        if (throwOnError) throw new Error(json.error || 'Gagal menyimpan data ke Spreadsheet.');
        return null;
      }
      if (json.spreadsheetId && json.spreadsheetUrl) {
        const meta: SpreadsheetSyncMeta = {
          spreadsheetId: json.spreadsheetId,
          spreadsheetUrl: json.spreadsheetUrl,
          lastSyncedAt: json.syncedAt || new Date().toISOString(),
        };
        saveStoredSpreadsheetMeta(meta);
        return meta;
      }
    } catch (err) {
      if (throwOnError) throw err;
    }
    return null;
  });
}
