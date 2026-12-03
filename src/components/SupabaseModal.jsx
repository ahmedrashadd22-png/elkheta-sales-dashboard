import React, { useState, useEffect } from 'react';
import { Cloud, X, CheckCircle2, AlertCircle, Loader2, Unplug, UploadCloud } from 'lucide-react';
import {
  getSupabaseConfig,
  saveSupabaseConfig,
  testSupabaseConnection,
  saveCloudDb
} from '../cloudEngine';

export default function SupabaseModal({ open, onClose, t, cloudDb, onConnected }) {
  const [url, setUrl] = useState('');
  const [anonKey, setAnonKey] = useState('');
  const [bucket, setBucket] = useState('elkheta-sales-db');
  const [testing, setTesting] = useState(false);
  const [syncing, setSyncing] = useState(false);
  const [statusMsg, setStatusMsg] = useState(null); // { type: 'ok' | 'err', text }

  useEffect(() => {
    if (open) {
      const cfg = getSupabaseConfig();
      setUrl(cfg.url || '');
      setAnonKey(cfg.anonKey || '');
      setBucket(cfg.bucket || 'elkheta-sales-db');
      setStatusMsg(null);
    }
  }, [open]);

  if (!open) return null;

  const handleTest = async () => {
    setTesting(true);
    setStatusMsg(null);
    try {
      const res = await testSupabaseConnection({ url, anonKey, bucket });
      setStatusMsg({
        type: 'ok',
        text: `الاتصال ناجح! تم الوصول للـ Bucket "${bucket}" (${res.filesCount} ملفات موجودة).`
      });
    } catch (err) {
      setStatusMsg({ type: 'err', text: err.message || 'فشل الاتصال بـ Supabase.' });
    } finally {
      setTesting(false);
    }
  };

  const handleSaveAndSync = async (pushLocalData = false) => {
    setSyncing(true);
    setStatusMsg(null);
    try {
      await testSupabaseConnection({ url, anonKey, bucket });
      saveSupabaseConfig({ url, anonKey, bucket });
      if (pushLocalData && cloudDb && (cloudDb.leads_total > 0 || (cloudDb.intel_payments || []).length > 0)) {
        await saveCloudDb(cloudDb, 'Initial sync to Supabase Storage');
      }
      setStatusMsg({
        type: 'ok',
        text: pushLocalData
          ? 'تم الربط ورفع الداتا الحالية إلى Supabase بنجاح!'
          : 'تم حفظ إعدادات Supabase وجاري تحميل الداتا السحابية...'
      });
      if (onConnected) await onConnected();
    } catch (err) {
      setStatusMsg({ type: 'err', text: err.message || 'حدث خطأ أثناء الحفظ.' });
    } finally {
      setSyncing(false);
    }
  };

  const handleDisconnect = async () => {
    saveSupabaseConfig({ url: '', anonKey: '', bucket: 'elkheta-sales-db' });
    setUrl('');
    setAnonKey('');
    setStatusMsg({ type: 'ok', text: 'تم فصل Supabase والعودة لوضع التخزين المحلي.' });
    if (onConnected) await onConnected();
  };

  return (
    <div
      onClick={onClose}
      className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/55 backdrop-blur-xs"
      dir="rtl"
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-xl rounded-3xl border overflow-hidden shadow-2xl"
        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
      >
        <div
          className="px-6 py-4 border-b flex items-center justify-between"
          style={{ backgroundColor: t.appliedBg, borderColor: t.cardBorder }}
        >
          <div className="flex items-center gap-3">
            <div className="p-2.5 rounded-2xl" style={{ backgroundColor: t.good, color: '#FDFBF7' }}>
              <Cloud size={20} />
            </div>
            <div>
              <h2 className="text-base font-black">ربط قاعدة البيانات السحابية (Supabase)</h2>
              <p className="text-[11px] font-semibold" style={{ color: t.textSecondary }}>
                اربط مشروعك على Supabase Storage عشان الداتا تشتغل أونلاين على كل الأجهزة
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

        <div className="p-6 space-y-4">
          <div className="space-y-3">
            <div>
              <label className="text-xs font-extrabold block mb-1" style={{ color: t.textSecondary }}>
                Supabase Project URL
              </label>
              <input
                type="text"
                dir="ltr"
                placeholder="https://xxxxxxxxxxxx.supabase.co"
                value={url}
                onChange={(e) => setUrl(e.target.value)}
                className="w-full px-3.5 py-2.5 rounded-xl border text-xs font-mono focus:outline-none"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              />
            </div>

            <div>
              <label className="text-xs font-extrabold block mb-1" style={{ color: t.textSecondary }}>
                Supabase Anon / Publishable Key
              </label>
              <input
                type="password"
                dir="ltr"
                placeholder="eyJhbGciOiJIUzI1NiIsInR5cCI6..."
                value={anonKey}
                onChange={(e) => setAnonKey(e.target.value)}
                className="w-full px-3.5 py-2.5 rounded-xl border text-xs font-mono focus:outline-none"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              />
            </div>

            <div>
              <label className="text-xs font-extrabold block mb-1" style={{ color: t.textSecondary }}>
                Storage Bucket Name
              </label>
              <input
                type="text"
                dir="ltr"
                placeholder="elkheta-sales-db"
                value={bucket}
                onChange={(e) => setBucket(e.target.value)}
                className="w-full px-3.5 py-2.5 rounded-xl border text-xs font-mono focus:outline-none"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              />
            </div>
          </div>

          <div
            className="p-3.5 rounded-2xl border text-[11px] leading-relaxed space-y-1"
            style={{ backgroundColor: t.altRowBg, borderColor: t.cardBorder, color: t.textSecondary }}
          >
            <div className="font-extrabold" style={{ color: t.textPrimary }}>
              خطوات التجهيز على Supabase (دقيقة واحدة):
            </div>
            <div>1. أنشئ مشروع مجاني على supabase.com وانسخ Project URL و Anon Key من Project Settings ← API.</div>
            <div>2. من Storage أنشئ Bucket باسم <code className="font-mono font-bold">elkheta-sales-db</code> وفعّل سياسة القراءة والكتابة (Policies).</div>
            <div>3. لو هترفع على GitHub Pages، حط نفس المتغيرات في GitHub Secrets عشان تشتغل تلقائياً على كل الأجهزة.</div>
          </div>

          {statusMsg && (
            <div
              className="p-3 rounded-xl border text-xs font-bold flex items-center gap-2"
              style={{
                backgroundColor: statusMsg.type === 'ok' ? t.goodSoft : t.BerrySoft,
                borderColor: statusMsg.type === 'ok' ? t.good : t.berry,
                color: statusMsg.type === 'ok' ? t.good : t.berry
              }}
            >
              {statusMsg.type === 'ok' ? <CheckCircle2 size={16} /> : <AlertCircle size={16} />}
              <span>{statusMsg.text}</span>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t" style={{ borderColor: t.cardBorder }}>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleTest}
                disabled={testing || !url || !anonKey}
                className="px-3.5 py-2 rounded-xl text-xs font-extrabold border cursor-pointer disabled:opacity-40 flex items-center gap-1.5"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              >
                {testing && <Loader2 size={13} className="animate-spin" />}
                <span>اختبار الاتصال</span>
              </button>
              {getSupabaseConfig().url && (
                <button
                  type="button"
                  onClick={handleDisconnect}
                  className="px-3 py-2 rounded-xl text-xs font-bold border cursor-pointer flex items-center gap-1"
                  style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.berry }}
                >
                  <Unplug size={13} />
                  <span>فصل</span>
                </button>
              )}
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => handleSaveAndSync(false)}
                disabled={syncing || !url || !anonKey}
                className="px-4 py-2 rounded-xl text-xs font-extrabold cursor-pointer disabled:opacity-40 flex items-center gap-1.5"
                style={{ backgroundColor: t.good, color: '#FDFBF7' }}
              >
                {syncing && <Loader2 size={13} className="animate-spin" />}
                <span>حفظ وسحب الداتا</span>
              </button>
              <button
                type="button"
                onClick={() => handleSaveAndSync(true)}
                disabled={syncing || !url || !anonKey}
                className="px-4 py-2 rounded-xl text-xs font-extrabold cursor-pointer disabled:opacity-40 flex items-center gap-1.5"
                style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
              >
                <UploadCloud size={14} />
                <span>حفظ ورفع الداتا الحالية</span>
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
