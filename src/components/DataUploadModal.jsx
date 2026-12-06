import React from 'react';
import { Upload, X, Database, Trash2, CheckCircle2, Loader2, Download } from 'lucide-react';

export default function DataUploadModal({
  open,
  onClose,
  t,
  dbSummary,
  files,
  paymentMode,
  setPaymentMode,
  onFileChange,
  onUploadAndSave,
  onClearTable,
  onDownloadUnmatched,
  uploading,
  uploadReport,
  storageStatus
}) {
  if (!open) return null;

  return (
    <div
      onClick={onClose}
      className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/55 backdrop-blur-xs"
      dir="rtl"
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-3xl max-h-[90vh] rounded-3xl border flex flex-col overflow-hidden shadow-2xl"
        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
      >
        {/* Header */}
        <div
          className="px-6 py-4 border-b flex items-center justify-between gap-3"
          style={{ backgroundColor: t.appliedBg, borderColor: t.cardBorder }}
        >
          <div className="flex items-center gap-3">
            <div className="p-2.5 rounded-2xl" style={{ backgroundColor: t.accent, color: '#FDFBF7' }}>
              <Database size={20} />
            </div>
            <div>
              <h2 className="text-lg font-black" style={{ color: t.textPrimary }}>
                إدارة وتحديث قاعدة البيانات
              </h2>
              <p className="text-xs font-semibold" style={{ color: t.textSecondary }}>
                {storageStatus?.mode === 'supabase'
                  ? `متصل بـ Supabase Cloud (${storageStatus.bucket}) — الحفظ فوري على كل الأجهزة`
                  : 'وضع التخزين المحلي (IndexedDB) — تقدر تربطه بـ Supabase من الإعدادات'}
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-2 rounded-xl border cursor-pointer"
            style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
          >
            <X size={18} />
          </button>
        </div>

        {/* Body */}
        <div className="p-6 overflow-y-auto space-y-5">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            {/* 1. CRM Leads Card */}
            <div className="p-4 rounded-2xl border space-y-3" style={{ backgroundColor: t.altRowBg, borderColor: t.cardBorder }}>
              <div className="flex items-center justify-between">
                <span className="text-sm font-extrabold" style={{ color: t.plum }}>
                  1. شيت الليدز (CRM Leads)
                </span>
                {(dbSummary?.leads_count || 0) > 0 && (
                  <button
                    onClick={() => onClearTable('leads', 'شيت الليدز')}
                    className="p-1.5 rounded-lg text-xs cursor-pointer"
                    style={{ backgroundColor: t.BerrySoft, color: t.berry }}
                    title="مسح شيت الليدز"
                  >
                    <Trash2 size={14} />
                  </button>
                )}
              </div>

              <div className="text-xs space-y-0.5" style={{ color: t.textSecondary }}>
                <div className="text-xl font-black tabular-nums" style={{ color: t.textPrimary }}>
                  {(dbSummary?.leads_count || 0).toLocaleString()}{' '}
                  <span className="text-xs font-semibold" style={{ color: t.textMuted }}>
                    رقم طالب وولي أمر
                  </span>
                </div>
                {dbSummary?.meta?.leads_file?.file && (
                  <div className="text-[11px] truncate" style={{ color: t.textMuted }}>
                    آخر ملف: {dbSummary.meta.leads_file.file} ({dbSummary.meta.leads_file.updated_at})
                  </div>
                )}
              </div>

              <label
                className="block p-3 rounded-xl border border-dashed text-center cursor-pointer transition-colors"
                style={{
                  backgroundColor: files.leads ? t.goodSoft : t.cardBg,
                  borderColor: files.leads ? t.good : t.cardStrongBorder
                }}
              >
                <input
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  onChange={(e) => onFileChange(e, 'leads')}
                  className="hidden"
                />
                <div className="text-xs font-extrabold" style={{ color: files.leads ? t.good : t.textPrimary }}>
                  {files.leads ? `✅ ${files.leads.name}` : '📂 اضغط لاختيار شيت الليدز (.xlsx / .csv)'}
                </div>
                <div className="text-[10px] mt-0.5" style={{ color: t.textMuted }}>
                  يستبدل قائمة الليدز ويسحب أرقام الطلاب وأولياء الأمور والسورسات تلقائياً
                </div>
              </label>
            </div>

            {/* 2. Unified Subscriptions Card */}
            <div className="p-4 rounded-2xl border space-y-3" style={{ backgroundColor: t.altRowBg, borderColor: t.cardBorder }}>
              <div className="flex items-center justify-between">
                <span className="text-sm font-extrabold" style={{ color: t.good }}>
                  2. شيت الاشتراكات (Subscriptions.xlsx)
                </span>
                {(dbSummary?.payment_total_count || 0) > 0 && (
                  <button
                    onClick={() => onClearTable('payment', 'شيت الاشتراكات')}
                    className="p-1.5 rounded-lg text-xs cursor-pointer"
                    style={{ backgroundColor: t.BerrySoft, color: t.berry }}
                    title="مسح شيت الاشتراكات"
                  >
                    <Trash2 size={14} />
                  </button>
                )}
              </div>

              <div className="text-xs space-y-1" style={{ color: t.textSecondary }}>
                <div className="text-xl font-black tabular-nums" style={{ color: t.textPrimary }}>
                  {(dbSummary?.payment_total_count || 0).toLocaleString()}{' '}
                  <span className="text-xs font-semibold" style={{ color: t.textMuted }}>
                    اشتراك ({Math.round(dbSummary?.payment_raw_total || 0).toLocaleString()} ج)
                  </span>
                </div>
                <div className="flex flex-wrap gap-1.5 text-[11px] font-bold">
                  <span className="px-2 py-0.5 rounded-md" style={{ backgroundColor: t.amberSoft, color: t.amber }}>
                    فوري: {(dbSummary?.fawry_count || 0).toLocaleString()}
                  </span>
                  <span className="px-2 py-0.5 rounded-md" style={{ backgroundColor: t.tealSoft, color: t.teal }}>
                    فودافون: {(dbSummary?.voda_count || 0).toLocaleString()}
                  </span>
                </div>
                {dbSummary?.meta?.intel_payment_file?.file && (
                  <div className="text-[11px] truncate" style={{ color: t.textMuted }}>
                    آخر ملف: {dbSummary.meta.intel_payment_file.file}
                    {dbSummary.meta.intel_payment_file.sheet ? ` [${dbSummary.meta.intel_payment_file.sheet}]` : ''}
                    {dbSummary.meta.intel_payment_file.updated_at ? ` (${dbSummary.meta.intel_payment_file.updated_at})` : ''}
                  </div>
                )}
              </div>

              {/* Append vs Replace Mode */}
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => setPaymentMode('replace')}
                  className="flex-1 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer"
                  style={{
                    backgroundColor: paymentMode === 'replace' ? t.accent : t.cardBg,
                    borderColor: paymentMode === 'replace' ? t.accent : t.cardBorder,
                    color: paymentMode === 'replace' ? '#FDFBF7' : t.textSecondary
                  }}
                >
                  🔄 استبدال الكل (Replace)
                </button>
                <button
                  type="button"
                  onClick={() => setPaymentMode('append')}
                  className="flex-1 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer"
                  style={{
                    backgroundColor: paymentMode === 'append' ? t.good : t.cardBg,
                    borderColor: paymentMode === 'append' ? t.good : t.cardBorder,
                    color: paymentMode === 'append' ? '#FDFBF7' : t.textSecondary
                  }}
                >
                  ➕ إضافة للقديم (Append)
                </button>
              </div>

              <label
                className="block p-3 rounded-xl border border-dashed text-center cursor-pointer transition-colors"
                style={{
                  backgroundColor: files.payment ? t.goodSoft : t.cardBg,
                  borderColor: files.payment ? t.good : t.cardStrongBorder
                }}
              >
                <input
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  onChange={(e) => onFileChange(e, 'payment')}
                  className="hidden"
                />
                <div className="text-xs font-extrabold" style={{ color: files.payment ? t.good : t.textPrimary }}>
                  {files.payment ? `✅ ${files.payment.name}` : '📂 اضغط لاختيار شيت Subscriptions.xlsx'}
                </div>
                <div className="text-[10px] mt-0.5" style={{ color: t.textMuted }}>
                  يقرأ شيت orders تلقائياً (فوري + فودافون) ويستبعد REFUNDED و CANCEL وأسعار ≤ 0 (ويدعم Payment.xlsx)
                </div>
              </label>
            </div>
          </div>

          {uploadReport && (
            <div
              className="p-3.5 rounded-2xl border text-xs font-bold flex items-center gap-2"
              style={{ backgroundColor: t.goodSoft, borderColor: t.good, color: t.good }}
            >
              <CheckCircle2 size={18} className="shrink-0" />
              <div>
                تم التحديث والحفظ بنجاح!
                {uploadReport.leads && ` الليدز: ${uploadReport.leads.total.toLocaleString()} صف.`}
                {uploadReport.payment && (
                  <>
                    {` الاشتراكات (${uploadReport.payment.sheetName || 'orders'}): ${uploadReport.payment.total.toLocaleString()} اشتراك صالح`}
                    {uploadReport.payment.excluded &&
                      (uploadReport.payment.excluded.refunded > 0 ||
                        uploadReport.payment.excluded.cancelled > 0 ||
                        uploadReport.payment.excluded.zeroOrNeg > 0) &&
                      ` (تم استبعاد: ${uploadReport.payment.excluded.refunded} Refund • ${uploadReport.payment.excluded.cancelled} Cancel • ${uploadReport.payment.excluded.zeroOrNeg} صفر/سالب)`}
                    .
                  </>
                )}
              </div>
            </div>
          )}

          {/* Footer Action Row */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t" style={{ borderColor: t.cardBorder }}>
            <button
              type="button"
              onClick={onDownloadUnmatched}
              disabled={!(dbSummary?.payment_total_count > 0)}
              className="px-4 py-2.5 rounded-xl text-xs font-extrabold border flex items-center gap-1.5 cursor-pointer disabled:opacity-40"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
            >
              <Download size={15} />
              <span>تحميل غير المطابقين (Unmatched .xlsx)</span>
            </button>

            <button
              type="button"
              onClick={onUploadAndSave}
              disabled={uploading || (!files.leads && !files.payment)}
              className="px-6 py-2.5 rounded-xl text-sm font-extrabold flex items-center gap-2 cursor-pointer disabled:opacity-50 shadow-sm"
              style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
            >
              {uploading ? (
                <>
                  <Loader2 size={16} className="animate-spin" />
                  <span>جاري المعالجة والحفظ...</span>
                </>
              ) : (
                <>
                  <Upload size={16} />
                  <span>معالجة وحفظ الشيتات الآن</span>
                </>
              )}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
