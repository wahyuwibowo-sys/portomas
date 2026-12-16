import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  BarChart3,
  CheckCircle2,
  Download,
  ExternalLink,
  FilePlus2,
  FileSpreadsheet,
  KeyRound,
  RefreshCw,
  Settings,
  X,
} from 'lucide-react';
import { useHumas } from '../context/HumasContext';
import {
  GalleryCategory,
  InquiryStatus,
  PartnerCategory,
} from '../types/humas';
import { isGasConfigured } from '../utils/driveUploader';

const PARTNER_CATEGORIES: PartnerCategory[] = [
  'DUDI / Perusahaan',
  'Instansi Pemerintah',
  'Perguruan Tinggi',
  'Komunitas',
];

const GALLERY_CATEGORIES: GalleryCategory[] = [
  'Penandatanganan MoU',
  'Kunjungan Industri',
  'Expo & Karier',
  'Pengabdian Masyarakat',
  'Lainnya',
];

const INQUIRY_STATUSES: InquiryStatus[] = ['Baru', 'Ditinjau', 'Ditindaklanjuti', 'Selesai'];

function csvCell(value: unknown): string {
  const str = String(value ?? '').replace(/"/g, '""');
  return `"${str}"`;
}

export const SpreadsheetRecapPanel: React.FC<{
  onOpenIntegrasi?: () => void;
}> = ({ onOpenIntegrasi }) => {
  const {
    user,
    authSource,
    isAdmin,
    hasWorkspaceToken,
    connectGoogleWorkspace,
    mouList,
    galleryList,
    publicationList,
    inquiryList,
    staffAccounts,
    spreadsheetId,
    spreadsheetUrl,
    spreadsheetTitle,
    spreadsheetOwnerEmail,
    foreignSpreadsheetDetected,
    lastSheetSyncAt,
    sheetSyncing,
    syncDatabaseToSpreadsheet,
  } = useHumas();

  const [syncResult, setSyncResult] = useState<{
    type: 'idle' | 'ok' | 'error';
    message: string;
    needsCodeUpdate?: boolean;
    needsWorkspaceAuth?: boolean;
  }>({ type: 'idle', message: '' });

  const [confirmMode, setConfirmMode] = useState<'create' | 'sync' | null>(null);
  const [newSheetTitle, setNewSheetTitle] = useState('HumasLoka_Database_Rekap');
  const [connectingGoogle, setConnectingGoogle] = useState(false);

  const stats = useMemo(() => {
    const mouAktif = mouList.filter((m) => m.status === 'Aktif').length;
    const mouSegera = mouList.filter((m) => m.status === 'Segera Berakhir').length;
    const mouBerakhir = mouList.filter((m) => m.status === 'Berakhir').length;
    const totalFoto = galleryList.reduce((sum, g) => sum + g.images.length, 0);
    const inquiryBaru = inquiryList.filter((q) => q.status === 'Baru').length;

    const mouByCategory = PARTNER_CATEGORIES.map((cat) => {
      const count = mouList.filter((m) => m.category === cat).length;
      const pct = mouList.length > 0 ? Math.round((count / mouList.length) * 1000) / 10 : 0;
      return { category: cat, count, pct };
    });

    const galleryByCategory = GALLERY_CATEGORIES.map((cat) => {
      const items = galleryList.filter((g) => g.category === cat);
      const photos = items.reduce((sum, g) => sum + g.images.length, 0);
      return { category: cat, count: items.length, photos };
    });

    const inquiryByStatus = INQUIRY_STATUSES.map((status) => ({
      status,
      count: inquiryList.filter((q) => q.status === status).length,
    }));

    return {
      mouAktif,
      mouSegera,
      mouBerakhir,
      totalFoto,
      inquiryBaru,
      mouByCategory,
      galleryByCategory,
      inquiryByStatus,
    };
  }, [mouList, galleryList, inquiryList]);

  const handleConnectGoogle = async () => {
    setConnectingGoogle(true);
    setSyncResult({ type: 'idle', message: '' });
    try {
      const ok = await connectGoogleWorkspace();
      if (ok) {
        setSyncResult({
          type: 'ok',
          message:
            'Izin Google Sheets & Drive berhasil dihubungkan ke akun Anda. Silakan buat atau sinkronkan Spreadsheet.',
        });
      } else {
        setSyncResult({
          type: 'error',
          message:
            'Login Google berhasil, namun izin Google Sheets & Drive belum diberikan. Ulangi dan centang seluruh izin Google Drive & Sheets pada pop-up.',
        });
      }
    } catch (err) {
      setSyncResult({
        type: 'error',
        message:
          err instanceof Error ? err.message : 'Gagal menghubungkan izin Google Workspace.',
      });
    } finally {
      setConnectingGoogle(false);
    }
  };

  const executeConfirmedSheetAction = async () => {
    if (!confirmMode) return;
    const mode = confirmMode;
    setSyncResult({ type: 'idle', message: '' });

    try {
      if (authSource !== 'spreadsheet' && !isGasConfigured() && !hasWorkspaceToken) {
        const granted = await connectGoogleWorkspace();
        if (!granted) {
          setSyncResult({
            type: 'error',
            needsWorkspaceAuth: true,
            message:
              'Izin Google Sheets & Drive belum aktif. Izinkan akses Spreadsheet & Drive pada pop-up Google lalu coba lagi.',
          });
          return;
        }
      }

      const res = await syncDatabaseToSpreadsheet(
        mode === 'create'
          ? { createNew: true, title: newSheetTitle.trim() || 'HumasLoka_Database_Rekap' }
          : undefined
      );
      if (res.ok) {
        setConfirmMode(null);
        setSyncResult({
          type: 'ok',
          message: res.message,
        });
      } else {
        setConfirmMode(null);
        setSyncResult({
          type: 'error',
          message: res.message,
          needsCodeUpdate: res.needsCodeUpdate,
          needsWorkspaceAuth: res.needsWorkspaceAuth,
        });
      }
    } catch (err) {
      setConfirmMode(null);
      setSyncResult({
        type: 'error',
        message: err instanceof Error ? err.message : 'Gagal memproses Google Spreadsheet.',
      });
    }
  };

  const handleDownloadCsv = () => {
    const lines: string[] = [];
    const nowLabel = new Date().toLocaleString('id-ID');

    lines.push(['REKAPITULASI DATABASE KEMITRAAN HUMASLOKA', `Diekspor: ${nowLabel}`].map(csvCell).join(','));
    lines.push('');
    lines.push(['RINGKASAN UTAMA', 'Jumlah'].map(csvCell).join(','));
    lines.push(['Total Mitra Kemitraan (MoU)', mouList.length].map(csvCell).join(','));
    lines.push(['MoU Status Aktif', stats.mouAktif].map(csvCell).join(','));
    lines.push(['MoU Segera Berakhir', stats.mouSegera].map(csvCell).join(','));
    lines.push(['MoU Berakhir', stats.mouBerakhir].map(csvCell).join(','));
    lines.push(['Total Kegiatan Dokumentasi', galleryList.length].map(csvCell).join(','));
    lines.push(['Total Foto Dokumentasi', stats.totalFoto].map(csvCell).join(','));
    lines.push(['Total Bukti Publikasi Media', publicationList.length].map(csvCell).join(','));
    lines.push(['Total Pengajuan Kerja Sama', inquiryList.length].map(csvCell).join(','));
    lines.push(['Pengajuan Status Baru', stats.inquiryBaru].map(csvCell).join(','));
    if (isAdmin) {
      lines.push(['Total Staf & Admin Terdaftar', staffAccounts.length].map(csvCell).join(','));
    }

    lines.push('');
    lines.push(['REKAP MITRA PER KATEGORI', 'Jumlah Mitra', 'Persentase (%)'].map(csvCell).join(','));
    stats.mouByCategory.forEach((row) => {
      lines.push([row.category, row.count, `${row.pct}%`].map(csvCell).join(','));
    });

    lines.push('');
    lines.push(
      ['DATA MOU MITRA', 'Kategori', 'Nomor MoU', 'Mulai', 'Berakhir', 'Status', 'URL PDF']
        .map(csvCell)
        .join(',')
    );
    mouList.forEach((m) => {
      lines.push(
        [m.partnerName, m.category, m.mouNumber, m.startDate, m.endDate, m.status, m.pdfPreviewUrl]
          .map(csvCell)
          .join(',')
      );
    });

    lines.push('');
    lines.push(
      ['DATA GALERI KEGIATAN', 'Kategori', 'Tanggal', 'Lokasi', 'Jumlah Foto', 'Deskripsi']
        .map(csvCell)
        .join(',')
    );
    galleryList.forEach((g) => {
      lines.push(
        [g.title, g.category, g.eventDate, g.location, g.images.length, g.description]
          .map(csvCell)
          .join(',')
      );
    });

    lines.push('');
    lines.push(
      ['DATA BUKTI PUBLIKASI', 'Nama Media', 'Tanggal Terbit', 'Link Artikel', 'URL Screenshot']
        .map(csvCell)
        .join(',')
    );
    publicationList.forEach((p) => {
      lines.push(
        [p.title, p.mediaName, p.publishedDate, p.articleUrl, p.screenshotUrl]
          .map(csvCell)
          .join(',')
      );
    });

    lines.push('');
    lines.push(
      ['DATA PENGAJUAN MITRA', 'PIC', 'Email', 'Telepon', 'Kerja Sama', 'Status', 'Pesan']
        .map(csvCell)
        .join(',')
    );
    inquiryList.forEach((q) => {
      lines.push(
        [
          q.organizationName,
          q.picName,
          q.email,
          q.phone,
          q.collaborationType,
          q.status,
          q.message,
        ]
          .map(csvCell)
          .join(',')
      );
    });

    const blob = new Blob([`\uFEFF${lines.join('\r\n')}`], {
      type: 'text/csv;charset=utf-8;',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Rekap_HumasLoka_${new Date().toISOString().slice(0, 10)}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  return (
    <div className="space-y-6">
      {/* Header & Sync Controls */}
      <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-5">
          <div className="flex items-start gap-3">
            <div className="w-10 h-10 rounded-xl bg-emerald-50 dark:bg-emerald-950/40 text-emerald-600 dark:text-emerald-400 flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div>
              <h2 className="font-display text-lg font-bold text-[#0F172A] dark:text-white">
                Rekap &amp; Sinkronisasi Google Spreadsheet
              </h2>
              <p className="text-xs text-slate-500 dark:text-slate-400 mt-1 leading-relaxed">
                Buat dan perbarui file Google Spreadsheet langsung di akun Google Anda (
                <code className="font-mono">00_REKAP_DASHBOARD</code> + 5 tab data) tanpa bergantung ke skrip pihak lain.
              </p>
              <div className="flex flex-wrap items-center gap-x-4 gap-y-1 mt-2 text-xs text-slate-600 dark:text-slate-300">
                <span>
                  Izin Google Sheets &amp; Drive:{' '}
                  <strong
                    className={
                      hasWorkspaceToken || isGasConfigured()
                        ? 'text-emerald-600 dark:text-emerald-400'
                        : 'text-amber-600 dark:text-amber-400'
                    }
                  >
                    {isGasConfigured()
                      ? 'Bridge Apps Script Kustom Aktif'
                      : hasWorkspaceToken
                        ? `Aktif (${user?.email || 'Akun Google'})`
                        : 'Perlu Hubungkan Sesi'}
                  </strong>
                </span>
                <span>
                  File Spreadsheet:{' '}
                  <strong
                    className={
                      foreignSpreadsheetDetected
                        ? 'text-amber-600 dark:text-amber-400'
                        : spreadsheetUrl
                          ? 'text-emerald-600 dark:text-emerald-400'
                          : 'text-slate-500'
                    }
                  >
                    {foreignSpreadsheetDetected
                      ? `Milik Akun Lain (${spreadsheetOwnerEmail})`
                      : spreadsheetUrl
                        ? spreadsheetTitle || 'HumasLoka_Database_Rekap'
                        : 'Belum Dibuat'}
                  </strong>
                </span>
                {lastSheetSyncAt && (
                  <span>
                    Sinkron terakhir:{' '}
                    <strong className="font-mono">
                      {new Date(lastSheetSyncAt).toLocaleString('id-ID')}
                    </strong>
                  </span>
                )}
              </div>
              {spreadsheetOwnerEmail && !foreignSpreadsheetDetected && (
                <p className="mt-1 text-[11px] font-mono text-slate-400">
                  Pemilik: {spreadsheetOwnerEmail}
                  {spreadsheetId ? ` · ID: ${spreadsheetId}` : ''}
                </p>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            {authSource !== 'spreadsheet' && !isGasConfigured() && !hasWorkspaceToken && (
              <button
                type="button"
                onClick={handleConnectGoogle}
                disabled={connectingGoogle}
                className="inline-flex items-center gap-1.5 px-3.5 py-2.5 rounded-lg bg-[#0284C7] hover:bg-[#0369A1] text-white text-xs font-semibold disabled:opacity-60 cursor-pointer"
              >
                <KeyRound className="w-3.5 h-3.5" />
                <span>
                  {connectingGoogle ? 'Menghubungkan...' : 'Hubungkan Google Sheets'}
                </span>
              </button>
            )}

            {spreadsheetId && !foreignSpreadsheetDetected && (
              <button
                type="button"
                onClick={() => setConfirmMode('sync')}
                disabled={sheetSyncing}
                className="inline-flex items-center gap-2 px-4 py-2.5 rounded-lg bg-[#0F172A] dark:bg-[#0284C7] text-white text-xs font-semibold hover:opacity-90 disabled:opacity-60 cursor-pointer"
              >
                <RefreshCw className={`w-4 h-4 ${sheetSyncing ? 'animate-spin' : ''}`} />
                <span>{sheetSyncing ? 'Menyinkronkan...' : 'Sinkron & Perbarui Rekap'}</span>
              </button>
            )}

            {authSource !== 'spreadsheet' && (
              <button
                type="button"
                onClick={() => {
                  setNewSheetTitle('HumasLoka_Database_Rekap');
                  setConfirmMode('create');
                }}
                disabled={sheetSyncing}
                className={`inline-flex items-center gap-1.5 px-4 py-2.5 rounded-lg text-xs font-semibold disabled:opacity-60 cursor-pointer ${
                  !spreadsheetId || foreignSpreadsheetDetected
                    ? 'bg-[#0F172A] dark:bg-[#0284C7] text-white hover:opacity-90'
                    : 'border border-slate-200 dark:border-slate-700 text-[#0F172A] dark:text-slate-100 hover:bg-slate-50 dark:hover:bg-slate-800'
                }`}
              >
                <FilePlus2 className="w-4 h-4" />
                <span>Buat Spreadsheet Baru (Akun Ini)</span>
              </button>
            )}

            {spreadsheetUrl && !foreignSpreadsheetDetected && (
              <a
                href={spreadsheetUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1.5 px-3.5 py-2.5 rounded-lg border border-emerald-300 dark:border-emerald-800 bg-emerald-50/70 dark:bg-emerald-950/30 text-emerald-700 dark:text-emerald-300 text-xs font-semibold hover:opacity-90"
              >
                <span>Buka Google Spreadsheet</span>
                <ExternalLink className="w-3.5 h-3.5" />
              </a>
            )}

            <button
              type="button"
              onClick={handleDownloadCsv}
              className="inline-flex items-center gap-1.5 px-3.5 py-2.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-semibold text-[#0F172A] dark:text-slate-100 hover:bg-slate-50 dark:hover:bg-slate-800 cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Unduh Rekap CSV</span>
            </button>
          </div>
        </div>

        {foreignSpreadsheetDetected && (
          <div className="mt-4 rounded-xl border border-amber-200 dark:border-amber-900/60 bg-amber-50/80 dark:bg-amber-950/30 p-4 text-xs text-amber-900 dark:text-amber-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex items-start gap-2.5">
              <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5 text-amber-600 dark:text-amber-400" />
              <span>
                Spreadsheet yang tersimpan sebelumnya dimiliki oleh akun{' '}
                <code className="font-mono">{spreadsheetOwnerEmail}</code>. Klik{' '}
                <strong>Buat Spreadsheet Baru (Akun Ini)</strong> untuk mengganti dengan
                Spreadsheet baru milik akun Anda (<code className="font-mono">{user?.email}</code>).
              </span>
            </div>
          </div>
        )}

        {syncResult.message && (
          <div
            className={`mt-4 rounded-xl border p-4 text-xs ${
              syncResult.type === 'error'
                ? 'border-rose-200 dark:border-rose-900/60 bg-rose-50/70 dark:bg-rose-950/30 text-rose-800 dark:text-rose-200'
                : 'border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/70 dark:bg-emerald-950/30 text-emerald-800 dark:text-emerald-200'
            }`}
          >
            <div className="flex items-start gap-2.5 font-semibold">
              {syncResult.type === 'error' ? (
                <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5 text-rose-600 dark:text-rose-400" />
              ) : (
                <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5 text-emerald-600 dark:text-emerald-400" />
              )}
              <div className="space-y-2">
                <p>{syncResult.message}</p>
                <div className="flex flex-wrap items-center gap-2">
                  {syncResult.type === 'ok' && spreadsheetUrl && (
                    <a
                      href={spreadsheetUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white dark:bg-slate-900 border border-current/20 font-semibold hover:opacity-85"
                    >
                      <span>Lihat Hasil Rekap di Google Spreadsheet</span>
                      <ExternalLink className="w-3.5 h-3.5" />
                    </a>
                  )}
                  {syncResult.needsWorkspaceAuth && (
                    <button
                      type="button"
                      onClick={handleConnectGoogle}
                      disabled={connectingGoogle}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#0F172A] dark:bg-[#0284C7] text-white font-semibold hover:opacity-90 cursor-pointer"
                    >
                      <KeyRound className="w-3.5 h-3.5" />
                      <span>Hubungkan Izin Google Sekarang</span>
                    </button>
                  )}
                  {syncResult.needsCodeUpdate && onOpenIntegrasi && isAdmin && (
                    <button
                      type="button"
                      onClick={onOpenIntegrasi}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-white dark:bg-slate-900 border border-current/20 font-semibold hover:opacity-85 cursor-pointer"
                    >
                      <Settings className="w-3.5 h-3.5" />
                      <span>Buka Pengaturan &amp; Integrasi</span>
                    </button>
                  )}
                </div>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Ringkasan Angka Utama */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-5">
          <p className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            Total Mitra MoU
          </p>
          <p className="font-display text-3xl font-bold text-[#0F172A] dark:text-white mt-1 tabular-nums">
            {mouList.length}
          </p>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-2">
            {stats.mouAktif} Aktif · {stats.mouSegera} Segera Berakhir · {stats.mouBerakhir} Berakhir
          </p>
        </div>

        <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-5">
          <p className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            Galeri Dokumentasi
          </p>
          <p className="font-display text-3xl font-bold text-[#0F172A] dark:text-white mt-1 tabular-nums">
            {galleryList.length}
          </p>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-2">
            Total {stats.totalFoto} foto tersimpan di Google Drive
          </p>
        </div>

        <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-5">
          <p className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            Bukti Publikasi Media
          </p>
          <p className="font-display text-3xl font-bold text-[#0F172A] dark:text-white mt-1 tabular-nums">
            {publicationList.length}
          </p>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-2">
            Terekap lengkap dengan tautan &amp; arsip tangkapan layar
          </p>
        </div>

        <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-5">
          <p className="text-xs font-semibold text-slate-500 dark:text-slate-400">
            Pengajuan Kerja Sama
          </p>
          <p className="font-display text-3xl font-bold text-[#0F172A] dark:text-white mt-1 tabular-nums">
            {inquiryList.length}
          </p>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-2">
            {stats.inquiryBaru} pengajuan berstatus Baru
          </p>
        </div>
      </div>

      {/* Tabel Rekap Kategori */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex items-center gap-2">
            <BarChart3 className="w-4 h-4 text-[#0284C7]" />
            <h3 className="font-display text-sm font-bold text-[#0F172A] dark:text-white">
              Rekap Mitra per Kategori
            </h3>
          </div>
          <table className="w-full text-left text-xs">
            <thead className="bg-slate-50 dark:bg-slate-950 text-slate-500 dark:text-slate-400">
              <tr>
                <th className="px-5 py-2.5 font-semibold">Kategori</th>
                <th className="px-4 py-2.5 font-semibold text-right">Jumlah</th>
                <th className="px-5 py-2.5 font-semibold text-right">Porsi</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {stats.mouByCategory.map((row) => (
                <tr key={row.category}>
                  <td className="px-5 py-3 font-medium text-[#0F172A] dark:text-slate-200">
                    {row.category}
                  </td>
                  <td className="px-4 py-3 text-right font-mono tabular-nums">{row.count}</td>
                  <td className="px-5 py-3 text-right font-mono tabular-nums text-slate-500">
                    {row.pct}%
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex items-center gap-2">
            <BarChart3 className="w-4 h-4 text-[#0284C7]" />
            <h3 className="font-display text-sm font-bold text-[#0F172A] dark:text-white">
              Rekap Galeri Kegiatan
            </h3>
          </div>
          <table className="w-full text-left text-xs">
            <thead className="bg-slate-50 dark:bg-slate-950 text-slate-500 dark:text-slate-400">
              <tr>
                <th className="px-5 py-2.5 font-semibold">Kategori</th>
                <th className="px-4 py-2.5 font-semibold text-right">Acara</th>
                <th className="px-5 py-2.5 font-semibold text-right">Foto</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {stats.galleryByCategory.map((row) => (
                <tr key={row.category}>
                  <td className="px-5 py-3 font-medium text-[#0F172A] dark:text-slate-200">
                    {row.category}
                  </td>
                  <td className="px-4 py-3 text-right font-mono tabular-nums">{row.count}</td>
                  <td className="px-5 py-3 text-right font-mono tabular-nums text-slate-500">
                    {row.photos}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex items-center gap-2">
            <BarChart3 className="w-4 h-4 text-[#0284C7]" />
            <h3 className="font-display text-sm font-bold text-[#0F172A] dark:text-white">
              Rekap Status Pengajuan Mitra
            </h3>
          </div>
          <table className="w-full text-left text-xs">
            <thead className="bg-slate-50 dark:bg-slate-950 text-slate-500 dark:text-slate-400">
              <tr>
                <th className="px-5 py-2.5 font-semibold">Status</th>
                <th className="px-5 py-2.5 font-semibold text-right">Jumlah</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {stats.inquiryByStatus.map((row) => (
                <tr key={row.status}>
                  <td className="px-5 py-3 font-medium text-[#0F172A] dark:text-slate-200">
                    {row.status}
                  </td>
                  <td className="px-5 py-3 text-right font-mono tabular-nums">{row.count}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Daftar Sheet yang dibuat di Google Spreadsheet */}
      <div className="rounded-2xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950 p-5">
        <p className="text-xs font-bold text-[#0F172A] dark:text-white mb-2">
          Struktur Tab Otomatis di Google Spreadsheet (<code className="font-mono">HumasLoka_Database_Rekap</code>):
        </p>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2 text-xs text-slate-600 dark:text-slate-300">
          <div>
            <code className="font-mono font-semibold text-[#0284C7]">00_REKAP_DASHBOARD</code> — Ringkasan &amp; rumus otomatis
          </div>
          <div>
            <code className="font-mono font-semibold text-[#0284C7]">01_Data_MoU_Mitra</code> — Seluruh arsip MoU &amp; tautan PDF
          </div>
          <div>
            <code className="font-mono font-semibold text-[#0284C7]">02_Galeri_Kegiatan</code> — Dokumentasi acara &amp; jumlah foto
          </div>
          <div>
            <code className="font-mono font-semibold text-[#0284C7]">03_Bukti_Publikasi</code> — Liputan media &amp; screenshot
          </div>
          <div>
            <code className="font-mono font-semibold text-[#0284C7]">04_Pengajuan_Mitra</code> — Kotak masuk &amp; status tindak lanjut
          </div>
          <div>
            <code className="font-mono font-semibold text-[#0284C7]">05_Daftar_Staf_Role</code> — Daftar admin &amp; staf HUMAS aktif
          </div>
        </div>
      </div>

      {/* Modal Konfirmasi Eksplisit Sebelum Membuat / Memperbarui Google Spreadsheet */}
      {confirmMode && (
        <div
          role="dialog"
          aria-modal="true"
          aria-label="Konfirmasi Operasi Google Spreadsheet"
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/75 backdrop-blur-xs"
          onClick={() => !sheetSyncing && setConfirmMode(null)}
        >
          <div
            className="w-full max-w-md rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 p-6 shadow-2xl space-y-4"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-4">
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-emerald-50 dark:bg-emerald-950/40 text-emerald-600 dark:text-emerald-400 flex items-center justify-center shrink-0">
                  {confirmMode === 'create' ? (
                    <FilePlus2 className="w-5 h-5" />
                  ) : (
                    <FileSpreadsheet className="w-5 h-5" />
                  )}
                </div>
                <div>
                  <h3 className="font-display text-base font-bold text-[#0F172A] dark:text-white">
                    {confirmMode === 'create'
                      ? 'Konfirmasi Buat Google Spreadsheet Baru'
                      : 'Konfirmasi Sinkronisasi Spreadsheet'}
                  </h3>
                  <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
                    Akun Google: <span className="font-mono">{user?.email || '-'}</span>
                  </p>
                </div>
              </div>
              <button
                type="button"
                disabled={sheetSyncing}
                onClick={() => setConfirmMode(null)}
                aria-label="Tutup konfirmasi"
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-900 dark:hover:text-white cursor-pointer disabled:opacity-50"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {confirmMode === 'create' && (
              <div>
                <label
                  htmlFor="new-sheet-title"
                  className="block text-xs font-semibold text-slate-700 dark:text-slate-300 mb-1.5"
                >
                  Nama File Google Spreadsheet Baru
                </label>
                <input
                  id="new-sheet-title"
                  type="text"
                  maxLength={140}
                  value={newSheetTitle}
                  onChange={(e) => setNewSheetTitle(e.target.value)}
                  className="w-full px-3.5 py-2 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs font-mono text-[#0F172A] dark:text-white focus:outline-none focus:border-[#0284C7]"
                />
              </div>
            )}

            <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-xs text-slate-600 dark:text-slate-300 space-y-1.5 leading-relaxed">
              <p className="font-semibold text-[#0F172A] dark:text-white">
                {confirmMode === 'create'
                  ? 'Akan membuat Spreadsheet baru di Google Drive akun Anda dan mengisi 6 tab berikut:'
                  : `Akan memperbarui 6 tab pada "${spreadsheetTitle}" dengan data Firestore terbaru:`}
              </p>
              <ul className="list-disc list-inside space-y-0.5 text-[11px]">
                <li>MoU Mitra: {mouList.length} data</li>
                <li>Galeri Kegiatan: {galleryList.length} album ({stats.totalFoto} foto)</li>
                <li>Bukti Publikasi Media: {publicationList.length} data</li>
                <li>Pengajuan Kemitraan: {inquiryList.length} data</li>
                {isAdmin && <li>Daftar Staf &amp; Role: {staffAccounts.length} akun</li>}
              </ul>
              {confirmMode === 'sync' && (
                <p className="text-[11px] text-amber-700 dark:text-amber-300 pt-1">
                  Data pada ke-6 tab tersebut di Google Spreadsheet akan diperbarui agar cocok dengan database aplikasi saat ini.
                </p>
              )}
            </div>

            {!hasWorkspaceToken && authSource !== 'spreadsheet' && !isGasConfigured() && (
              <p className="text-[11px] text-[#0284C7] dark:text-sky-400">
                Saat Anda klik lanjutkan, jendela izin Google akan terbuka untuk mengotorisasi akses Google Sheets &amp; Drive pada akun Anda.
              </p>
            )}

            <div className="flex items-center justify-end gap-2.5 pt-2">
              <button
                type="button"
                disabled={sheetSyncing}
                onClick={() => setConfirmMode(null)}
                className="px-4 py-2 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 cursor-pointer disabled:opacity-50"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={sheetSyncing}
                onClick={executeConfirmedSheetAction}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-[#0F172A] dark:bg-[#0284C7] text-white text-xs font-semibold hover:opacity-90 cursor-pointer disabled:opacity-60"
              >
                {confirmMode === 'create' ? (
                  <FilePlus2 className="w-3.5 h-3.5" />
                ) : (
                  <RefreshCw className={`w-3.5 h-3.5 ${sheetSyncing ? 'animate-spin' : ''}`} />
                )}
                <span>
                  {sheetSyncing
                    ? 'Memproses...'
                    : confirmMode === 'create'
                      ? 'Buat & Sinkronkan Sekarang'
                      : 'Ya, Sinkronkan Sekarang'}
                </span>
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
