import { clearWorkspaceAccessToken } from '../firebase';
import {
  ActivityGallery,
  MouPartner,
  PartnershipInquiry,
  PublicationProof,
} from '../types/humas';

export class WorkspaceAuthError extends Error {
  public readonly code: 'workspace_token_missing' | 'workspace_token_expired';

  constructor(
    message: string,
    code: 'workspace_token_missing' | 'workspace_token_expired' = 'workspace_token_expired'
  ) {
    super(message);
    this.name = 'WorkspaceAuthError';
    this.code = code;
  }
}

const DRIVE_ROOT_FOLDER_NAME = 'HumasLoka_Arsip_Sekolah';
const DRIVE_SUBFOLDERS = {
  mou_pdf: '01_Dokumen_MoU_PDF',
  partner_logos: '02_Logo_Mitra',
  activity_gallery: '03_Galeri_Kegiatan',
  publication_proofs: '04_Bukti_Publikasi',
} as const;

export type NativeDriveFolder = keyof typeof DRIVE_SUBFOLDERS;

export const SHEET_TAB_TITLES = {
  REKAP: '00_REKAP_DASHBOARD',
  MOU: '01_Data_MoU_Mitra',
  GALLERY: '02_Galeri_Kegiatan',
  PUBLICATIONS: '03_Bukti_Publikasi',
  INQUIRIES: '04_Pengajuan_Mitra',
  STAFF: '05_Daftar_Staf_Role',
} as const;

const ORDERED_SHEET_TABS = [
  SHEET_TAB_TITLES.REKAP,
  SHEET_TAB_TITLES.MOU,
  SHEET_TAB_TITLES.GALLERY,
  SHEET_TAB_TITLES.PUBLICATIONS,
  SHEET_TAB_TITLES.INQUIRIES,
  SHEET_TAB_TITLES.STAFF,
] as const;

async function workspaceFetch(
  url: string,
  accessToken: string,
  init: RequestInit = {}
): Promise<Response> {
  if (!accessToken) {
    throw new WorkspaceAuthError(
      'Izin Google Sheets & Drive belum aktif di sesi ini. Klik "Hubungkan Google" terlebih dahulu.',
      'workspace_token_missing'
    );
  }
  const headers = new Headers(init.headers || {});
  headers.set('Authorization', `Bearer ${accessToken}`);
  const res = await fetch(url, { ...init, headers });
  if (res.status === 401) {
    clearWorkspaceAccessToken();
    throw new WorkspaceAuthError(
      'Sesi izin Google Workspace telah kedaluwarsa (401). Silakan hubungkan kembali akun Google Anda.',
      'workspace_token_expired'
    );
  }
  return res;
}

function escapeDriveQuery(val: string): string {
  return val.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}

async function findOrCreateDriveFolder(
  accessToken: string,
  name: string,
  parentId?: string
): Promise<string> {
  const qParts = [
    `mimeType = 'application/vnd.google-apps.folder'`,
    `name = '${escapeDriveQuery(name)}'`,
    'trashed = false',
  ];
  if (parentId) {
    qParts.push(`'${escapeDriveQuery(parentId)}' in parents`);
  }
  const searchUrl = `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(
    qParts.join(' and ')
  )}&fields=files(id,name)&pageSize=5`;

  const listRes = await workspaceFetch(searchUrl, accessToken);
  if (listRes.ok) {
    const listJson = (await listRes.json()) as { files?: Array<{ id?: string }> };
    const existingId = listJson.files?.[0]?.id;
    if (existingId) return existingId;
  }

  const createRes = await workspaceFetch(
    'https://www.googleapis.com/drive/v3/files?fields=id,name',
    accessToken,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        name,
        mimeType: 'application/vnd.google-apps.folder',
        ...(parentId ? { parents: [parentId] } : {}),
      }),
    }
  );
  if (!createRes.ok) {
    const errText = await createRes.text().catch(() => '');
    throw new Error(`Gagal membuat folder Google Drive "${name}" (${createRes.status}): ${errText}`);
  }
  const created = (await createRes.json()) as { id: string };
  return created.id;
}

export async function ensureNativeDriveFolder(
  accessToken: string,
  folder: NativeDriveFolder
): Promise<string> {
  const rootId = await findOrCreateDriveFolder(accessToken, DRIVE_ROOT_FOLDER_NAME);
  return findOrCreateDriveFolder(accessToken, DRIVE_SUBFOLDERS[folder], rootId);
}

export async function uploadFileToNativeDrive(
  accessToken: string,
  file: File,
  mimeType: string,
  folder: NativeDriveFolder,
  onProgress?: (percent: number, label: string) => void
): Promise<{
  fileId: string;
  fileName: string;
  mimeType: string;
  isPubliclyShared: boolean;
  shareWarning: string;
}> {
  onProgress?.(35, `Menyiapkan folder "${DRIVE_SUBFOLDERS[folder]}" di Google Drive...`);
  const folderId = await ensureNativeDriveFolder(accessToken, folder);

  onProgress?.(55, `Mengunggah ${file.name} ke Google Drive...`);
  const metadata = {
    name: file.name,
    mimeType,
    parents: [folderId],
  };

  const form = new FormData();
  form.append('metadata', new Blob([JSON.stringify(metadata)], { type: 'application/json' }));
  form.append('file', file);

  const uploadRes = await workspaceFetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,mimeType',
    accessToken,
    {
      method: 'POST',
      body: form,
    }
  );

  if (!uploadRes.ok) {
    const errText = await uploadRes.text().catch(() => '');
    throw new Error(`Gagal mengunggah berkas ke Google Drive (${uploadRes.status}): ${errText}`);
  }

  const uploaded = (await uploadRes.json()) as { id: string; name?: string; mimeType?: string };
  onProgress?.(85, 'Mengatur izin baca tautan publik Google Drive...');

  let isPubliclyShared = false;
  let shareWarning = '';
  try {
    const permRes = await workspaceFetch(
      `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(uploaded.id)}/permissions`,
      accessToken,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ role: 'reader', type: 'anyone' }),
      }
    );
    if (permRes.ok) {
      isPubliclyShared = true;
    } else {
      shareWarning =
        'Berkas tersimpan di Google Drive Anda, namun domain sekolah membatasi berbagi tautan publik otomatis. Pastikan akses lihat berkas di Drive disetel ke "Siapa saja yang memiliki link" jika ingin ditampilkan ke publik.';
    }
  } catch (err) {
    if (err instanceof WorkspaceAuthError) throw err;
    shareWarning =
      'Berkas tersimpan di Google Drive Anda, tetapi izin baca publik perlu dikonfirmasi di Google Drive.';
  }

  onProgress?.(100, 'Berhasil diunggah ke Google Drive.');
  return {
    fileId: uploaded.id,
    fileName: uploaded.name || file.name,
    mimeType: uploaded.mimeType || mimeType,
    isPubliclyShared,
    shareWarning,
  };
}

export async function deleteNativeDriveFile(accessToken: string, fileId: string): Promise<void> {
  if (!accessToken || !fileId || fileId.startsWith('sim_')) return;
  try {
    await workspaceFetch(
      `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}`,
      accessToken,
      { method: 'DELETE' }
    );
  } catch (err) {
    if (err instanceof WorkspaceAuthError) throw err;
    console.warn('Gagal menghapus berkas Drive:', err);
  }
}

export interface CreatedSpreadsheetInfo {
  spreadsheetId: string;
  spreadsheetUrl: string;
  spreadsheetTitle: string;
}

export async function createHumasSpreadsheet(
  accessToken: string,
  title = 'HumasLoka_Database_Rekap'
): Promise<CreatedSpreadsheetInfo> {
  const body = {
    properties: {
      title,
      locale: 'id_ID',
    },
    sheets: ORDERED_SHEET_TABS.map((tabTitle, index) => ({
      properties: {
        title: tabTitle,
        index,
        gridProperties: {
          frozenRowCount: tabTitle === SHEET_TAB_TITLES.REKAP ? 0 : 1,
        },
      },
    })),
  };

  const res = await workspaceFetch('https://sheets.googleapis.com/v4/spreadsheets', accessToken, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body),
  });

  if (!res.ok) {
    const errText = await res.text().catch(() => '');
    throw new Error(`Gagal membuat Google Spreadsheet baru (${res.status}): ${errText}`);
  }

  const created = (await res.json()) as {
    spreadsheetId: string;
    spreadsheetUrl?: string;
    properties?: { title?: string };
  };

  return {
    spreadsheetId: created.spreadsheetId,
    spreadsheetUrl:
      created.spreadsheetUrl ||
      `https://docs.google.com/spreadsheets/d/${created.spreadsheetId}/edit`,
    spreadsheetTitle: created.properties?.title || title,
  };
}

interface SpreadsheetMetadataResponse {
  spreadsheetId: string;
  spreadsheetUrl?: string;
  properties?: { title?: string };
  sheets?: Array<{ properties?: { sheetId?: number; title?: string } }>;
}

export async function fetchSpreadsheetMetadata(
  accessToken: string,
  spreadsheetId: string
): Promise<SpreadsheetMetadataResponse> {
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
    spreadsheetId
  )}?fields=spreadsheetId,spreadsheetUrl,properties.title,sheets(properties(sheetId,title))`;

  const res = await workspaceFetch(url, accessToken);
  if (!res.ok) {
    const errText = await res.text().catch(() => '');
    throw new Error(
      res.status === 403 || res.status === 404
        ? `Spreadsheet tidak dapat diakses dengan akun Google ini (${res.status}). Buat Spreadsheet baru di bawah agar terikat ke akun Anda.`
        : `Gagal membaca metadata Spreadsheet (${res.status}): ${errText}`
    );
  }
  return (await res.json()) as SpreadsheetMetadataResponse;
}

function formatDateValue(val: unknown): string {
  if (!val) return '';
  if (typeof val === 'string') return val;
  if (typeof val === 'object' && typeof (val as { toDate?: () => Date }).toDate === 'function') {
    try {
      return (val as { toDate: () => Date }).toDate().toISOString();
    } catch {
      return '';
    }
  }
  return String(val);
}

export interface NativeSpreadsheetSyncInput {
  mouPartners: MouPartner[];
  activityGallery: ActivityGallery[];
  publicationProofs: PublicationProof[];
  partnershipInquiries: PartnershipInquiry[];
  staffRows?: Array<{
    uid: string;
    name: string;
    email: string;
    role: string;
    statusLabel: string;
  }>;
  ownerEmail?: string;
}

export async function syncAllToNativeSpreadsheet(
  accessToken: string,
  spreadsheetId: string,
  payload: NativeSpreadsheetSyncInput
): Promise<{
  spreadsheetId: string;
  spreadsheetUrl: string;
  spreadsheetTitle: string;
  syncedAt: string;
}> {
  const meta = await fetchSpreadsheetMetadata(accessToken, spreadsheetId);
  const existingSheets = new Map<string, number>();
  (meta.sheets || []).forEach((s) => {
    if (s.properties?.title && typeof s.properties.sheetId === 'number') {
      existingSheets.set(s.properties.title, s.properties.sheetId);
    }
  });

  const missingTabs = ORDERED_SHEET_TABS.filter((t) => !existingSheets.has(t));
  if (missingTabs.length > 0) {
    const addRes = await workspaceFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          requests: missingTabs.map((title) => ({
            addSheet: {
              properties: {
                title,
                gridProperties: {
                  frozenRowCount: title === SHEET_TAB_TITLES.REKAP ? 0 : 1,
                },
              },
            },
          })),
        }),
      }
    );
    if (!addRes.ok) {
      const errText = await addRes.text().catch(() => '');
      throw new Error(`Gagal menyiapkan tab Spreadsheet (${addRes.status}): ${errText}`);
    }
    const refreshed = await fetchSpreadsheetMetadata(accessToken, spreadsheetId);
    existingSheets.clear();
    (refreshed.sheets || []).forEach((s) => {
      if (s.properties?.title && typeof s.properties.sheetId === 'number') {
        existingSheets.set(s.properties.title, s.properties.sheetId);
      }
    });
  }

  // Clear existing data across our 6 managed tabs
  await workspaceFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values:batchClear`,
    accessToken,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        ranges: ORDERED_SHEET_TABS.map((t) => `'${t}'!A:Z`),
      }),
    }
  );

  const nowIso = new Date().toISOString();
  const syncedLabel = new Date().toLocaleString('id-ID');

  const mouRows = payload.mouPartners.map((m) => [
    m.id,
    m.partnerName,
    m.category,
    m.mouNumber,
    m.scope,
    m.startDate,
    m.endDate,
    m.status,
    m.logoUrl || '',
    m.pdfPreviewUrl || '',
    formatDateValue(m.updatedAt || m.createdAt) || nowIso,
  ]);

  const galleryRows = payload.activityGallery.map((g) => [
    g.id,
    g.title,
    g.category,
    g.eventDate,
    g.location,
    g.description,
    g.images.length,
    g.images[0]?.url || '',
    formatDateValue(g.updatedAt || g.createdAt) || nowIso,
  ]);

  const publicationRows = payload.publicationProofs.map((p) => [
    p.id,
    p.title,
    p.mediaName,
    p.publishedDate,
    p.articleUrl,
    p.screenshotUrl || '',
    formatDateValue(p.updatedAt || p.createdAt) || nowIso,
  ]);

  const inquiryRows = payload.partnershipInquiries.map((q) => [
    q.id,
    q.organizationName,
    q.picName,
    q.email,
    q.phone,
    q.collaborationType,
    q.message,
    q.status,
    formatDateValue(q.updatedAt || q.createdAt) || nowIso,
  ]);

  const staffRows = (payload.staffRows || []).map((s) => [
    s.uid,
    s.name,
    s.email,
    s.role,
    s.statusLabel,
    nowIso,
  ]);

  const rekapRows: (string | number)[][] = [
    ['REKAPITULASI DATABASE KEMITRAAN HUMASLOKA', `Akun Pemilik: ${payload.ownerEmail || '-'}`],
    ['Diperbarui Pada', syncedLabel],
    [''],
    ['INDIKATOR UTAMA', 'JUMLAH', 'KETERANGAN'],
    [
      'Total Mitra Kemitraan (MoU)',
      `=COUNTA('${SHEET_TAB_TITLES.MOU}'!A2:A)`,
      'Seluruh dokumen MoU tercatat',
    ],
    [
      'MoU Status Aktif',
      `=COUNTIF('${SHEET_TAB_TITLES.MOU}'!H2:H,"Aktif")`,
      'Kerja sama masih berlaku',
    ],
    [
      'MoU Segera Berakhir',
      `=COUNTIF('${SHEET_TAB_TITLES.MOU}'!H2:H,"Segera Berakhir")`,
      'Perlu peninjauan perpanjangan',
    ],
    [
      'MoU Berakhir',
      `=COUNTIF('${SHEET_TAB_TITLES.MOU}'!H2:H,"Berakhir")`,
      'Arsip periode sebelumnya',
    ],
    [
      'Total Kegiatan Dokumentasi',
      `=COUNTA('${SHEET_TAB_TITLES.GALLERY}'!A2:A)`,
      'Album kegiatan di galeri',
    ],
    [
      'Total Foto Dokumentasi',
      `=SUM('${SHEET_TAB_TITLES.GALLERY}'!G2:G)`,
      'Akumulasi seluruh foto kegiatan',
    ],
    [
      'Total Bukti Publikasi Media',
      `=COUNTA('${SHEET_TAB_TITLES.PUBLICATIONS}'!A2:A)`,
      'Liputan media & arsip screenshot',
    ],
    [
      'Total Pengajuan Kerja Sama',
      `=COUNTA('${SHEET_TAB_TITLES.INQUIRIES}'!A2:A)`,
      'Kotak masuk mitra eksternal',
    ],
    [
      'Pengajuan Berstatus Baru',
      `=COUNTIF('${SHEET_TAB_TITLES.INQUIRIES}'!H2:H,"Baru")`,
      'Menunggu tindak lanjut HUMAS',
    ],
    [
      'Total Staf & Admin Terdaftar',
      `=COUNTA('${SHEET_TAB_TITLES.STAFF}'!A2:A)`,
      'Pengelola portal terotorisasi',
    ],
  ];

  const dataUpdates = [
    {
      range: `'${SHEET_TAB_TITLES.REKAP}'!A1`,
      values: rekapRows,
    },
    {
      range: `'${SHEET_TAB_TITLES.MOU}'!A1`,
      values: [
        [
          'ID',
          'Nama Mitra',
          'Kategori',
          'Nomor MoU',
          'Ruang Lingkup',
          'Tanggal Mulai',
          'Tanggal Berakhir',
          'Status',
          'URL Logo',
          'URL PDF Preview',
          'Diperbarui',
        ],
        ...mouRows,
      ],
    },
    {
      range: `'${SHEET_TAB_TITLES.GALLERY}'!A1`,
      values: [
        [
          'ID',
          'Judul Kegiatan',
          'Kategori',
          'Tanggal Kegiatan',
          'Lokasi',
          'Deskripsi',
          'Jumlah Foto',
          'URL Foto Utama',
          'Diperbarui',
        ],
        ...galleryRows,
      ],
    },
    {
      range: `'${SHEET_TAB_TITLES.PUBLICATIONS}'!A1`,
      values: [
        [
          'ID',
          'Judul Berita',
          'Nama Media',
          'Tanggal Terbit',
          'Link Artikel Asli',
          'URL Screenshot',
          'Diperbarui',
        ],
        ...publicationRows,
      ],
    },
    {
      range: `'${SHEET_TAB_TITLES.INQUIRIES}'!A1`,
      values: [
        [
          'ID',
          'Nama Instansi / DUDI',
          'Nama PIC',
          'Email',
          'Telepon / WA',
          'Bentuk Kerja Sama',
          'Pesan / Proposal',
          'Status',
          'Diperbarui',
        ],
        ...inquiryRows,
      ],
    },
    {
      range: `'${SHEET_TAB_TITLES.STAFF}'!A1`,
      values: [
        ['UID', 'Nama Staf', 'Email', 'Role', 'Status Akun', 'Diperbarui'],
        ...staffRows,
      ],
    },
  ];

  const writeRes = await workspaceFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        valueInputOption: 'USER_ENTERED',
        data: dataUpdates,
      }),
    }
  );

  if (!writeRes.ok) {
    const errText = await writeRes.text().catch(() => '');
    throw new Error(`Gagal menulis data ke Google Spreadsheet (${writeRes.status}): ${errText}`);
  }

  // Apply clean header styling on row 1 for data tabs & header rows for Rekap
  const formatRequests: unknown[] = [];
  ORDERED_SHEET_TABS.forEach((title) => {
    const sheetId = existingSheets.get(title);
    if (typeof sheetId !== 'number') return;
    const isRekap = title === SHEET_TAB_TITLES.REKAP;
    formatRequests.push({
      repeatCell: {
        range: {
          sheetId,
          startRowIndex: isRekap ? 3 : 0,
          endRowIndex: isRekap ? 4 : 1,
          startColumnIndex: 0,
          endColumnIndex: isRekap ? 3 : 11,
        },
        cell: {
          userEnteredFormat: {
            backgroundColor: { red: 0.06, green: 0.09, blue: 0.16 },
            textFormat: {
              foregroundColor: { red: 1, green: 1, blue: 1 },
              bold: true,
            },
          },
        },
        fields: 'userEnteredFormat(backgroundColor,textFormat)',
      },
    });
  });

  if (formatRequests.length > 0) {
    await workspaceFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
        spreadsheetId
      )}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ requests: formatRequests }),
      }
    ).catch(() => {
      // Formatting is visual polish; do not fail sync if style update fails
    });
  }

  return {
    spreadsheetId,
    spreadsheetUrl:
      meta.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`,
    spreadsheetTitle: meta.properties?.title || 'HumasLoka_Database_Rekap',
    syncedAt: nowIso,
  };
}
