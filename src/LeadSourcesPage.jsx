import React, { useState, useMemo, useEffect, useRef } from 'react';
import XLSX from 'xlsx-js-style';
import {
  Users,
  UserPlus,
  RefreshCw,
  Target,
  Download,
  Calendar,
  ChevronDown,
  ChevronUp,
  Search,
  Sparkles,
  Layers,
  ListTree,
  RotateCcw,
  HelpCircle
} from 'lucide-react';
import { computeLeadSourcesAnalytics } from './cloudEngine';
import { formatCycleLabel } from './i18n';

export default function LeadSourcesPage({ cloudDb, t, lang = 'ar' }) {
  const isEn = lang === 'en';
  const cur = isEn ? 'EGP' : 'ج';
  // Default dynamically to the latest available Business Cycle (21st -> 20th)
  const [startDate, setStartDate] = useState('2026-11-21');
  const [endDate, setEndDate] = useState('2026-12-20');
  const didAutoInitCycle = useRef(false);
  const [viewMode, setViewMode] = useState('unified'); // 'unified' (11 groups) | 'raw' (27 raw sources)
  const [categoryFilter, setCategoryFilter] = useState('all'); // 'all' | 'distributed' | 'self_coded'
  const [targetNewStudents, setTargetNewStudents] = useState(1000);
  const [crBasis, setCrBasis] = useState('overall'); // 'overall' | 'cohort'
  const [expandedGroups, setExpandedGroups] = useState({});
  const [searchQuery, setSearchQuery] = useState('');
  const [sortBy, setSortBy] = useState('periodNewStudents');
  const [tooltipsEnabled, setTooltipsEnabled] = useState(true);
  const [hoverInfo, setHoverInfo] = useState(null);

  const openTip = (e, info) => {
    if (!tooltipsEnabled || !info) return;
    const rect = e.currentTarget.getBoundingClientRect();
    const cardWidth = 340;
    const half = cardWidth / 2;
    const vw = typeof window !== 'undefined' ? window.innerWidth : 1280;
    const centerX = Math.max(half + 16, Math.min(vw - half - 16, rect.left + rect.width / 2));
    const showBelow = rect.top < 210;
    const anchorY = showBelow ? rect.bottom + 10 : rect.top - 10;
    setHoverInfo({
      ...info,
      x: centerX,
      y: anchorY,
      showBelow
    });
  };

  const closeTip = () => {
    if (hoverInfo) setHoverInfo(null);
  };

  const getTipProps = (title, desc, formula = '', example = '') => ({
    onMouseEnter: (e) => openTip(e, { title, desc, formula, example }),
    onMouseLeave: closeTip
  });

  const renderThWithTip = (label, title, desc, formula = '', example = '') => (
    <div
      className="inline-flex items-center gap-1 cursor-help select-none"
      onMouseEnter={(e) => openTip(e, { title, desc, formula, example })}
      onMouseLeave={closeTip}
    >
      <span>{label}</span>
      {tooltipsEnabled && (
        <HelpCircle size={13} className="shrink-0 opacity-75" style={{ color: t.accent }} />
      )}
    </div>
  );

  const analytics = useMemo(() => {
    if (!cloudDb) return null;
    return computeLeadSourcesAnalytics(cloudDb, startDate, endDate);
  }, [cloudDb, startDate, endDate]);

  useEffect(() => {
    if (didAutoInitCycle.current) return;
    if (analytics?.businessCycles && analytics.businessCycles.length > 0) {
      const latest = analytics.businessCycles[0];
      didAutoInitCycle.current = true;
      if (latest.startDate && latest.endDate && (latest.startDate !== startDate || latest.endDate !== endDate)) {
        setStartDate(latest.startDate);
        setEndDate(latest.endDate);
      }
    }
  }, [analytics, startDate, endDate]);

  if (!analytics) {
    return (
      <div
        className="p-12 rounded-3xl border text-center font-bold"
        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textSecondary }}
      >
        جاري تحميل وتحليل مصادر الليدز والاشتراكات...
      </div>
    );
  }

  const { summary: s, businessCycles, unifiedSources, rawSources, unmatchedStats } = analytics;

  const toggleExpandGroup = (uid) => {
    setExpandedGroups((prev) => ({ ...prev, [uid]: !prev[uid] }));
  };

  const activeRows = useMemo(() => {
    const baseList = viewMode === 'unified' ? unifiedSources : rawSources;
    const q = searchQuery.trim().toLowerCase();
    return baseList
      .filter((item) => {
        if (categoryFilter !== 'all' && item.category !== categoryFilter) return false;
        if (!q) return true;
        return (
          item.rawSource.toLowerCase().includes(q) ||
          item.unifiedLabel.toLowerCase().includes(q) ||
          (item.shortAr && item.shortAr.toLowerCase().includes(q))
        );
      })
      .sort((a, b) => {
        if (sortBy === 'overallCR') return b.overallCR - a.overallCR || b.periodNewStudents - a.periodNewStudents;
        if (sortBy === 'totalLeads') return b.totalLeads - a.totalLeads;
        if (sortBy === 'overallAOV') return b.overallAOV - a.overallAOV;
        return b.periodNewStudents - a.periodNewStudents || b.allTimeSubStudents - a.allTimeSubStudents;
      });
  }, [viewMode, unifiedSources, rawSources, categoryFilter, searchQuery, sortBy]);

  // Helper to compute required leads for the user's custom targetNewStudents
  const getLeadsNeeded = (item) => {
    const target = Math.max(1, Number(targetNewStudents) || 1000);
    if (crBasis === 'cohort' && item.cohortNewCR > 0) {
      return {
        leadsNeeded: Math.ceil(target / (item.cohortNewCR / 100)),
        usedCR: item.cohortNewCR,
        basisLabel: 'CR دفعة الشهر',
        expectedRev: Math.round(target * (item.periodNewARPU || item.overallARPU))
      };
    }
    if (item.overallCR > 0) {
      return {
        leadsNeeded: Math.ceil(target / (item.overallCR / 100)),
        usedCR: item.overallCR,
        basisLabel: 'CR السورس العام',
        expectedRev: Math.round(target * (item.periodNewARPU || item.overallARPU))
      };
    }
    return { leadsNeeded: 0, usedCR: 0, basisLabel: '-', expectedRev: 0 };
  };

  // Top #1 Overall New Student Source & Top #1 Distributed New Student Source
  const topOverallNewSource = useMemo(() => {
    return [...unifiedSources].sort((a, b) => b.periodNewStudents - a.periodNewStudents)[0] || null;
  }, [unifiedSources]);

  const topDistributedNewSource = useMemo(() => {
    return (
      [...unifiedSources]
        .filter((u) => u.category === 'distributed')
        .sort((a, b) => b.periodNewStudents - a.periodNewStudents)[0] || null
    );
  }, [unifiedSources]);

  const fmtInt = (n) => Math.round(Number(n) || 0).toLocaleString();

  // Styled Multi-Sheet Excel Export
  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const periodLabel =
      startDate || endDate ? `من ${startDate || 'البداية'} إلى ${endDate || 'النهاية'}` : 'كل الفترات (All Time)';

    const createStyledSheet = (titleText, subtitleText, rowsData) => {
      if (!rowsData || rowsData.length === 0) {
        const emptyWs = XLSX.utils.aoa_to_sheet([[titleText], [subtitleText], ['لا توجد بيانات']]);
        emptyWs['!views'] = [{ rightToLeft: true }];
        return emptyWs;
      }
      const headers = Object.keys(rowsData[0]);
      const colCount = headers.length;
      const aoa = [
        [titleText, ...Array(colCount - 1).fill('')],
        [subtitleText, ...Array(colCount - 1).fill('')],
        headers,
        ...rowsData.map((r) => headers.map((h) => r[h] ?? ''))
      ];
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!views'] = [{ rightToLeft: true }];
      ws['!merges'] = [
        { s: { r: 0, c: 0 }, e: { r: 0, c: colCount - 1 } },
        { s: { r: 1, c: 0 }, e: { r: 1, c: colCount - 1 } }
      ];
      ws['!rows'] = [{ hpt: 32 }, { hpt: 24 }, { hpt: 28 }, ...rowsData.map(() => ({ hpt: 22 }))];
      ws['!cols'] = headers.map((h, cIdx) => {
        let maxLen = h.length;
        for (let rIdx = 0; rIdx < rowsData.length; rIdx++) {
          const valStr = String(rowsData[rIdx][h] ?? '');
          if (valStr.length > maxLen) maxLen = valStr.length;
        }
        return { wch: Math.min(Math.max(maxLen + 5, 14), cIdx <= 1 ? 36 : 26) };
      });

      const borderThin = {
        top: { style: 'thin', color: { rgb: 'D6C7B2' } },
        bottom: { style: 'thin', color: { rgb: 'D6C7B2' } },
        left: { style: 'thin', color: { rgb: 'D6C7B2' } },
        right: { style: 'thin', color: { rgb: 'D6C7B2' } }
      };

      for (let R = 0; R < aoa.length; R++) {
        for (let C = 0; C < colCount; C++) {
          const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
          if (!ws[cellRef]) ws[cellRef] = { t: 's', v: '' };
          if (R === 0) {
            ws[cellRef].s = {
              fill: { fgColor: { rgb: '2A1F18' } },
              font: { name: 'Cairo', sz: 13, bold: true, color: { rgb: 'FCF9F6' } },
              alignment: { horizontal: 'center', vertical: 'center', wrapText: true }
            };
          } else if (R === 1) {
            ws[cellRef].s = {
              fill: { fgColor: { rgb: 'F4ECE1' } },
              font: { name: 'Cairo', sz: 10, bold: true, color: { rgb: '6E5A4F' } },
              alignment: { horizontal: 'center', vertical: 'center', wrapText: true }
            };
          } else if (R === 2) {
            ws[cellRef].s = {
              fill: { fgColor: { rgb: 'B85D3B' } },
              font: { name: 'Cairo', sz: 11, bold: true, color: { rgb: 'FFFFFF' } },
              alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
              border: borderThin
            };
          } else {
            const isEven = (R - 3) % 2 === 1;
            const isNumber = typeof ws[cellRef].v === 'number';
            ws[cellRef].s = {
              fill: { fgColor: { rgb: isEven ? 'FAF6F0' : 'FFFFFF' } },
              font: { name: 'Cairo', sz: 10, bold: C <= 1, color: { rgb: '2A1F18' } },
              alignment: {
                horizontal: isNumber ? 'center' : C <= 1 ? 'right' : 'center',
                vertical: 'center',
                wrapText: true
              },
              border: borderThin
            };
          }
        }
      }
      return ws;
    };

    const subtitle = `الفترة المحددة: ${periodLabel} | إجمالي طلاب الفترة: ${s.periodGrandStudents.toLocaleString()} طالب (جدد New: ${s.periodGrandNewStudents.toLocaleString()} | تجديد Renewal: ${s.periodGrandRenewalStudents.toLocaleString()})`;

    // Sheet 1: Business Cycles (21st to 20th)
    const sheet1Rows = businessCycles.map((c) => ({
      'شهر البيزنس (من 21 إلى 20)': c.label,
      'من تاريخ': c.startDate,
      'إلى تاريخ': c.endDate,
      'إجمالي الطلاب المشتركين': c.totalStudents,
      'طلاب جدد لأول مرة (New Students)': c.newStudents,
      'نسبة الطلاب الجدد (New %)': `${c.newPct}%`,
      'طلاب تجديد (Renewal Students)': c.renewalStudents,
      'نسبة التجديد (Renewal %)': `${c.renewalPct}%`,
      'إجمالي العمليات': c.totalOrders,
      'إجمالي الإيراد (EGP)': Math.round(c.totalRevenue),
      'إيراد الطلاب الجدد (New Rev)': Math.round(c.newRevenue),
      'إيراد التجديدات (Renewal Rev)': Math.round(c.renewalRevenue),
      'متوسط فاتورة الطالب الجديد (New ARPU)': `${Math.round(c.newARPU)} ج`,
      'متوسط أوردر الطالب الجديد (New AOV)': `${Math.round(c.newAOV)} ج`
    }));
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('1. ملخص شهور البيزنس (من يوم 21 ليوم 20) — الطلاب الجدد (New) مقابل التجديد (Renewal)', subtitle, sheet1Rows),
      '1_شهور_البيزنس_New_Renewal'
    );

    // Sheet 2: Unified Sources
    const targetNum = Math.max(1, Number(targetNewStudents) || 1000);
    const sheet2Rows = [...unifiedSources, unmatchedStats].map((u, idx) => {
      const calc = getLeadsNeeded(u);
      return {
        '#': u.unifiedId === 'UNMATCHED' ? '—' : idx + 1,
        'السورس الموحد': u.shortAr || u.unifiedLabel,
        'نوع السورس': u.category === 'distributed' ? 'داتا موزعة' : u.category === 'self_coded' ? 'تكويد سيلز' : 'غير مربوط',
        'عدد السورسات الفرعية': u.subSources ? u.subSources.length : 1,
        'إجمالي الليدز': u.totalLeads,
        'إجمالي المشتركين': u.allTimeSubStudents,
        'نسبة التحويل (CR %)': `${u.overallCR}%`,
        'متوسط الأوردر (AOV)': `${Math.round(u.overallAOV)} ج`,
        'متوسط فاتورة الطالب (ARPU)': `${Math.round(u.overallARPU)} ج`,
        'مشتركو الفترة (إجمالي)': u.periodTotalStudents,
        'طلاب جدد (New)': u.periodNewStudents,
        'طلاب تجديد (Renewal)': u.periodRenewalStudents,
        'نسبة الجدد داخل السورس (New %)': `${u.periodNewPct}%`,
        'إيراد السورس في الفترة (EGP)': Math.round(u.periodRevenue),
        [`الليدز المطلوبة لإدخال ${targetNum} طالب جديد`]: calc.leadsNeeded > 0 ? calc.leadsNeeded : '—',
        [`الإيراد المتوقع لـ ${targetNum} طالب جديد`]: calc.expectedRev > 0 ? calc.expectedRev : '—'
      };
    });
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet(`2. تقييم السورسات الموحدة وحاسبة توزيع الداتا لإدخال ${targetNum} طالب جديد`, subtitle, sheet2Rows),
      '2_السورسات_الموحدة'
    );

    // Sheet 3: All 27 Raw Sources
    const sheet3Rows = rawSources.map((r, idx) => {
      const calc = getLeadsNeeded(r);
      return {
        '#': idx + 1,
        'السورس الأصلي في شيت الليدز': r.rawSource,
        'المجموعة الموحدة التابع لها': r.shortAr || r.unifiedLabel,
        'إجمالي الليدز': r.totalLeads,
        'إجمالي المشتركين': r.allTimeSubStudents,
        'نسبة التحويل (CR %)': `${r.overallCR}%`,
        'متوسط الأوردر (AOV)': `${Math.round(r.overallAOV)} ج`,
        'متوسط فاتورة الطالب (ARPU)': `${Math.round(r.overallARPU)} ج`,
        'مشتركو الفترة (إجمالي)': r.periodTotalStudents,
        'طلاب جدد (New)': r.periodNewStudents,
        'طلاب تجديد (Renewal)': r.periodRenewalStudents,
        'نسبة الجدد %': `${r.periodNewPct}%`,
        'إيراد الفترة (EGP)': Math.round(r.periodRevenue),
        [`ليدز مطلوبة لـ ${targetNum} طالب جديد`]: calc.leadsNeeded > 0 ? calc.leadsNeeded : '—'
      };
    });
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('3. تفصيل الـ 27 سورس الأصليين في شيت الليدز (قبل الدمج)', subtitle, sheet3Rows),
      '3_تفصيل_27_سورس'
    );

    const fileTag = startDate || endDate ? `${startDate || 'Start'}_to_${endDate || 'End'}` : 'All_Time';
    XLSX.writeFile(wb, `Elkheta_Lead_Sources_And_New_Students_${fileTag}.xlsx`);
  };

  return (
    <div className="space-y-5" dir={isEn ? 'ltr' : 'rtl'}>
      {/* Floating Hover Explanation Tooltip */}
      {tooltipsEnabled && hoverInfo && (
        <div
          className="fixed z-50 pointer-events-none transition-opacity duration-150"
          style={{
            left: `${hoverInfo.x}px`,
            top: `${hoverInfo.y}px`,
            transform: hoverInfo.showBelow ? 'translate(-50%, 0)' : 'translate(-50%, -100%)',
            width: '340px',
            maxWidth: '92vw'
          }}
          dir={isEn ? 'ltr' : 'rtl'}
        >
          <div
            className={`p-4 rounded-2xl border-2 shadow-2xl space-y-2 ${isEn ? 'text-left' : 'text-right'}`}
            style={{
              backgroundColor: t.cardBg,
              borderColor: t.accent,
              color: t.textPrimary,
              boxShadow: '0 20px 45px rgba(0,0,0,0.45)'
            }}
          >
            <div className="flex items-center gap-2 border-b pb-1.5" style={{ borderColor: t.cardBorder }}>
              <HelpCircle size={16} style={{ color: t.accent }} className="shrink-0" />
              <span className="text-xs font-extrabold" style={{ color: t.accent }}>
                💡 {hoverInfo.title}
              </span>
            </div>
            <p className="text-xs leading-relaxed font-medium" style={{ color: t.textPrimary }}>
              {hoverInfo.desc}
            </p>
            {hoverInfo.formula && (
              <div
                className="p-2 rounded-xl text-[11px] font-bold border"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.good }}
              >
                📐 {isEn ? 'Formula:' : 'المعادلة:'} {hoverInfo.formula}
              </div>
            )}
            {hoverInfo.example && (
              <div className="text-[11px] font-semibold" style={{ color: t.amber }}>
                📌 {isEn ? 'Example:' : 'مثال:'} {hoverInfo.example}
              </div>
            )}
          </div>
        </div>
      )}

      {/* =================================================================== */}
      {/* BLOCK 1: CLEAN HEADER + SINGLE-LINE MONTH TABS                      */}
      {/* =================================================================== */}
      <section
        className="p-5 md:p-6 rounded-[26px] border space-y-4"
        style={{
          backgroundColor: t.cardBg,
          borderColor: t.cardBorder,
          boxShadow: t.shadow
        }}
      >
        {/* Top Row: Title + Export Excel */}
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="p-3 rounded-2xl shrink-0" style={{ backgroundColor: t.accentSoft, color: t.accent }}>
              <Target size={24} />
            </div>
            <div>
              <h2 className="text-lg md:text-2xl font-extrabold" style={{ color: t.textPrimary }}>
                {isEn
                  ? 'Lead Sources Analytics • New vs Renewal Students'
                  : 'تحليل مصادر الليدز • الطلاب الجدد (New) مقابل التجديد (Renewal)'}
              </h2>
              <p className="text-xs md:text-sm mt-0.5 font-medium" style={{ color: t.textSecondary }}>
                {isEn ? (
                  <>
                    Total Leads Sheet: <b>{s.totalLeadsRows.toLocaleString()} leads</b> unified into{' '}
                    <b>{unifiedSources.length} core sources</b> • Business month cycle: 21st to 20th
                  </>
                ) : (
                  <>
                    إجمالي شيت الليدز: <b>{s.totalLeadsRows.toLocaleString()} ليد</b> موحدين في{' '}
                    <b>{unifiedSources.length} سورس أساسي</b> • نظام شهور البيزنس من يوم 21 ليوم 20
                  </>
                )}
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 self-start md:self-auto">
            <button
              type="button"
              onClick={() => {
                setTooltipsEnabled((prev) => !prev);
                setHoverInfo(null);
              }}
              className="px-3.5 py-2.5 rounded-2xl text-xs font-extrabold border flex items-center gap-1.5 cursor-pointer transition-all"
              style={{
                backgroundColor: tooltipsEnabled ? t.amberSoft : t.inputBg,
                borderColor: tooltipsEnabled ? t.amber : t.cardBorder,
                color: tooltipsEnabled ? t.amber : t.textSecondary
              }}
            >
              <HelpCircle size={15} />
              <span>
                {isEn
                  ? tooltipsEnabled
                    ? '💡 Hover Tooltips: ON'
                    : '💡 Hover Tooltips: OFF'
                  : tooltipsEnabled
                  ? '💡 شرح الأرقام بالماوس: مفعل'
                  : '💡 شرح الأرقام بالماوس: متوقف'}
              </span>
            </button>

            <button
              type="button"
              onClick={handleExportExcel}
              className="px-5 py-2.5 rounded-2xl text-xs md:text-sm font-extrabold flex items-center gap-2 cursor-pointer transition-all hover:scale-[1.02] shrink-0"
              style={{
                backgroundColor: t.good,
                color: '#FCF9F6',
                boxShadow: t.shadow
              }}
            >
              <Download size={17} />
              <span>{isEn ? 'Download Excel (.xlsx)' : 'تحميل شيت الإكسيل (.xlsx)'}</span>
            </button>
          </div>
        </div>

        {/* Bottom Row: Clean Single-Row Business Month Selector Pills + Custom Date */}
        <div
          className="pt-4 border-t flex flex-col xl:flex-row xl:items-center justify-between gap-3"
          style={{ borderColor: t.cardBorder }}
        >
          <div className="flex flex-wrap items-center gap-2">
            <span className={`text-xs font-extrabold flex items-center gap-1.5 ${isEn ? 'mr-1' : 'ml-1'}`} style={{ color: t.textSecondary }}>
              <Calendar size={16} style={{ color: t.accent }} />
              <span>{isEn ? 'Month:' : 'اختر الشهر:'}</span>
            </span>

            {businessCycles.map((cyc, idx) => {
              const isSelected = startDate === cyc.startDate && endDate === cyc.endDate;
              return (
                <button
                  key={cyc.id}
                  type="button"
                  onClick={() => {
                    setStartDate(cyc.startDate);
                    setEndDate(cyc.endDate);
                  }}
                  className="px-4 py-2 rounded-xl text-xs md:text-sm font-extrabold border transition-all cursor-pointer flex items-center gap-2"
                  style={{
                    backgroundColor: isSelected ? t.accent : t.inputBg,
                    borderColor: isSelected ? t.accent : t.cardBorder,
                    color: isSelected ? '#FCF9F6' : t.textPrimary
                  }}
                >
                  <span>{idx === 0 ? `🔥 ${formatCycleLabel(cyc, lang, true)}` : formatCycleLabel(cyc, lang, false)}</span>
                  <span
                    className="px-2 py-0.5 rounded-lg text-[11px] font-bold"
                    style={{
                      backgroundColor: isSelected ? 'rgba(255,255,255,0.2)' : t.cardBg,
                      color: isSelected ? '#FFFFFF' : t.textSecondary
                    }}
                  >
                    {cyc.totalStudents.toLocaleString()} {isEn ? 'students' : 'طالب'}
                  </span>
                </button>
              );
            })}
          </div>

          {/* Compact Custom Date Range */}
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <span className="font-bold" style={{ color: t.textMuted }}>{isEn ? 'Custom:' : 'فترة مخصصة:'}</span>
            <input
              type="date"
              value={startDate}
              onChange={(e) => setStartDate(e.target.value)}
              className="rounded-xl px-2.5 py-1.5 border font-bold"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
            />
            <span style={{ color: t.textMuted }}>{isEn ? '→' : '⬅️'}</span>
            <input
              type="date"
              value={endDate}
              onChange={(e) => setEndDate(e.target.value)}
              className="rounded-xl px-2.5 py-1.5 border font-bold"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
            />
            {businessCycles?.[0] &&
              (startDate !== businessCycles[0].startDate || endDate !== businessCycles[0].endDate) && (
                <button
                  type="button"
                  onClick={() => {
                    setStartDate(businessCycles[0].startDate);
                    setEndDate(businessCycles[0].endDate);
                  }}
                  className="px-2.5 py-1.5 rounded-xl font-bold border flex items-center gap-1 cursor-pointer"
                  style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.accent }}
                >
                  <RotateCcw size={13} />
                  <span>{isEn ? 'Latest' : 'الأحدث'}</span>
                </button>
              )}
          </div>
        </div>
      </section>

      {/* =================================================================== */}
      {/* BLOCK 2: 3 ULTRA-CLEAN KPI CARDS + VISUAL SPLIT BAR                 */}
      {/* =================================================================== */}
      <section className="space-y-3">
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
          {/* Card 1: Total Subscribers in Selected Period */}
          <div
            {...getTipProps(
              isEn ? 'Total Subscribers in Period' : 'إجمالي المشتركين في الشهر المحدد',
              isEn
                ? 'Unique paying students during the selected month or range (both first-time New and Renewal students).'
                : 'عدد الطلاب الفريدين الذين قاموا بعملية دفع ناجحة خلال الشهر أو الفترة المحددة (سواء كانوا طلاباً جُدداً لأول مرة أو طلاب تجديد).',
              isEn ? 'Total = New + Renewal' : 'إجمالي مشتركين الشهر = طلاب جُدد (New) + طلاب تجديد (Renewal)',
              isEn
                ? `${s.periodGrandStudents.toLocaleString()} = ${s.periodGrandNewStudents.toLocaleString()} New + ${s.periodGrandRenewalStudents.toLocaleString()} Renewal`
                : `${s.periodGrandStudents.toLocaleString()} طالب = ${s.periodGrandNewStudents.toLocaleString()} جديد + ${s.periodGrandRenewalStudents.toLocaleString()} تجديد`
            )}
            className="p-5 rounded-[24px] border flex flex-col justify-between cursor-help"
            style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
          >
            <div className="flex items-start justify-between gap-2">
              <div>
                <span className="text-xs md:text-sm font-extrabold block" style={{ color: t.textSecondary }}>
                  {isEn ? 'Total Subscribers (Period)' : 'إجمالي المشتركين في الشهر'}
                </span>
                <div className="flex items-baseline gap-2 mt-2">
                  <span className="text-3xl md:text-4xl font-extrabold" style={{ color: t.textPrimary }}>
                    {s.periodGrandStudents.toLocaleString()}
                  </span>
                  <span className="text-xs font-bold" style={{ color: t.textMuted }}>
                    {isEn ? 'unique students' : 'طالب فريد'}
                  </span>
                </div>
              </div>
              <div className="p-2.5 rounded-2xl" style={{ backgroundColor: t.accentSoft, color: t.accent }}>
                <Users size={22} />
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2.5 mt-4 pt-3 border-t" style={{ borderColor: t.cardBorder }}>
              <div className="p-2.5 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
                <span className="text-[11px] font-bold block" style={{ color: t.textMuted }}>
                  {isEn ? 'Total Revenue' : 'إجمالي الإيراد'}
                </span>
                <span className="text-sm md:text-base font-extrabold" style={{ color: t.good }}>
                  {fmtInt(s.periodGrandRevenue)} {cur}
                </span>
              </div>
              <div className="p-2.5 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
                <span className="text-[11px] font-bold block" style={{ color: t.textMuted }}>
                  {isEn ? 'Total Orders' : 'إجمالي العمليات'}
                </span>
                <span className="text-sm md:text-base font-extrabold" style={{ color: t.textPrimary }}>
                  {s.periodGrandOrders.toLocaleString()} {isEn ? 'orders' : 'اشتراك'}
                </span>
              </div>
            </div>
          </div>

          {/* Card 2: NEW Students (First Time Ever) */}
          <div
            {...getTipProps(
              isEn ? 'First-Time New Students' : 'الطلاب الجُدد لأول مرة (New Students)',
              isEn
                ? 'Students who subscribed in this period with zero prior payments before the period start date.'
                : 'الطالب الجديد (New) هو طالب اشترك في هذا الشهر، ولم يسبق لرقم تليفونه أي اشتراك في أي شهر سابق قبل بداية هذه الفترة.',
              isEn ? 'firstEverDate falls inside selected period' : 'أول تاريخ دفع للطالب يقع داخل الفترة المحددة',
              isEn
                ? `${s.periodGrandNewStudents.toLocaleString()} New (${s.periodGrandNewPct}% of period)`
                : `${s.periodGrandNewStudents.toLocaleString()} طالب جديد يمثلون ${s.periodGrandNewPct}% من مشتركين الشهر`
            )}
            className="p-5 rounded-[24px] border-2 flex flex-col justify-between cursor-help"
            style={{ backgroundColor: t.cardBg, borderColor: t.good, boxShadow: t.shadow }}
          >
            <div>
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs md:text-sm font-extrabold flex items-center gap-1.5" style={{ color: t.good }}>
                  <UserPlus size={18} />
                  <span>{isEn ? 'New Students (First-Time)' : 'طلاب جُدد لأول مرة (New)'}</span>
                </span>
                <span
                  className="px-3 py-1 rounded-full text-xs font-extrabold"
                  style={{ backgroundColor: t.goodSoft, color: t.good }}
                >
                  {s.periodGrandNewPct}% {isEn ? 'share' : 'من الشهر'}
                </span>
              </div>

              <div className="flex items-baseline gap-2 mt-2">
                <span className="text-3xl md:text-4xl font-extrabold" style={{ color: t.good }}>
                  {s.periodGrandNewStudents.toLocaleString()}
                </span>
                <span className="text-xs font-bold" style={{ color: t.textSecondary }}>
                  {isEn ? 'new students (first ever)' : 'طالب جديد (أول اشتراك لهم)'}
                </span>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2.5 mt-4 pt-3 border-t" style={{ borderColor: t.cardBorder }}>
              <div className="p-2.5 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
                <span className="text-[11px] font-bold block" style={{ color: t.textMuted }}>
                  {isEn ? 'New Students Revenue' : 'إيراد الطلاب الجدد'}
                </span>
                <span className="text-sm md:text-base font-extrabold" style={{ color: t.good }}>
                  {fmtInt(s.periodGrandNewRevenue)} {cur}
                </span>
              </div>
              <div className="p-2.5 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
                <span className="text-[11px] font-bold block" style={{ color: t.textMuted }}>
                  {isEn ? 'Avg Revenue / Student' : 'متوسط فاتورة الطالب'}
                </span>
                <span className="text-sm md:text-base font-extrabold" style={{ color: t.textPrimary }}>
                  {fmtInt(s.periodNewARPU)} {cur}{' '}
                  <span className="text-[11px] font-normal" style={{ color: t.textMuted }}>
                    ({isEn ? 'AOV' : 'الأوردر'} {fmtInt(s.periodNewAOV)} {cur})
                  </span>
                </span>
              </div>
            </div>
          </div>

          {/* Card 3: RENEWAL Students */}
          <div
            {...getTipProps(
              isEn ? 'Renewal Students' : 'طلاب التجديد (Renewal Students)',
              isEn
                ? 'Students who paid in a prior month and came back to subscribe again during this period.'
                : 'طالب التجديد (Renewal) هو طالب اشترك في الشهور السابقة ثم عاد واشترك مرة أخرى في هذا الشهر.',
              isEn ? 'firstEverDate < period start + order inside period' : 'أول تاريخ دفع للطالب كان قبل بداية الشهر المحدد + له دفع جديد داخل الشهر',
              isEn
                ? `${s.periodGrandRenewalStudents.toLocaleString()} Renewal (${s.periodGrandRenewalPct}% of period)`
                : `${s.periodGrandRenewalStudents.toLocaleString()} طالب تجديد يمثلون ${s.periodGrandRenewalPct}% من مشتركين الشهر`
            )}
            className="p-5 rounded-[24px] border-2 flex flex-col justify-between cursor-help"
            style={{ backgroundColor: t.cardBg, borderColor: t.teal, boxShadow: t.shadow }}
          >
            <div>
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs md:text-sm font-extrabold flex items-center gap-1.5" style={{ color: t.teal }}>
                  <RefreshCw size={17} />
                  <span>{isEn ? 'Renewal Students' : 'طلاب تجديد (Renewal)'}</span>
                </span>
                <span
                  className="px-3 py-1 rounded-full text-xs font-extrabold"
                  style={{ backgroundColor: t.tealSoft, color: t.teal }}
                >
                  {s.periodGrandRenewalPct}% {isEn ? 'share' : 'من الشهر'}
                </span>
              </div>

              <div className="flex items-baseline gap-2 mt-2">
                <span className="text-3xl md:text-4xl font-extrabold" style={{ color: t.teal }}>
                  {s.periodGrandRenewalStudents.toLocaleString()}
                </span>
                <span className="text-xs font-bold" style={{ color: t.textSecondary }}>
                  {isEn ? 'returning students' : 'طالب تجديد (لهم اشتراكات سابقة)'}
                </span>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2.5 mt-4 pt-3 border-t" style={{ borderColor: t.cardBorder }}>
              <div className="p-2.5 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
                <span className="text-[11px] font-bold block" style={{ color: t.textMuted }}>
                  {isEn ? 'Renewal Revenue' : 'إيراد التجديدات'}
                </span>
                <span className="text-sm md:text-base font-extrabold" style={{ color: t.teal }}>
                  {fmtInt(s.periodGrandRenewalRevenue)} {cur}
                </span>
              </div>
              <div className="p-2.5 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
                <span className="text-[11px] font-bold block" style={{ color: t.textMuted }}>
                  {isEn ? 'Avg Revenue / Student' : 'متوسط فاتورة الطالب'}
                </span>
                <span className="text-sm md:text-base font-extrabold" style={{ color: t.textPrimary }}>
                  {fmtInt(s.periodRenewalARPU)} {cur}{' '}
                  <span className="text-[11px] font-normal" style={{ color: t.textMuted }}>
                    ({isEn ? 'AOV' : 'الأوردر'} {fmtInt(s.periodRenewalAOV)} {cur})
                  </span>
                </span>
              </div>
            </div>
          </div>
        </div>

        {/* Clean Single-Row Visual Split Bar + Top Source Highlight */}
        <div
          className="p-4 rounded-2xl border flex flex-col lg:flex-row lg:items-center justify-between gap-4"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}
        >
          {/* Left: Visual Split Bar */}
          <div className="flex-1 space-y-1.5">
            <div className="flex items-center justify-between text-xs font-extrabold">
              <span style={{ color: t.good }}>
                🟢 {isEn ? 'New Students:' : 'طلاب جُدد (New):'} {s.periodGrandNewStudents.toLocaleString()}{' '}
                {isEn ? '' : 'طالب '}({s.periodGrandNewPct}%)
              </span>
              <span style={{ color: t.teal }}>
                🔵 {isEn ? 'Renewal Students:' : 'طلاب تجديد (Renewal):'} {s.periodGrandRenewalStudents.toLocaleString()}{' '}
                {isEn ? '' : 'طالب '}({s.periodGrandRenewalPct}%)
              </span>
            </div>
            <div className="w-full h-3 rounded-full overflow-hidden flex" style={{ backgroundColor: t.inputBg }}>
              <div style={{ width: `${s.periodGrandNewPct}%`, backgroundColor: t.good }} />
              <div style={{ width: `${s.periodGrandRenewalPct}%`, backgroundColor: t.teal }} />
            </div>
          </div>

          {/* Right: Top New Sources Summary Pill */}
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {topOverallNewSource && (
              <div
                className="px-3.5 py-2 rounded-xl border text-xs flex items-center gap-2"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}
              >
                <Sparkles size={15} style={{ color: t.amber }} />
                <span className="font-bold" style={{ color: t.textMuted }}>
                  {isEn ? 'Top New Source:' : 'أعلى سورس طلاب جُدد:'}
                </span>
                <b style={{ color: t.textPrimary }}>
                  {isEn ? topOverallNewSource.unifiedId : topOverallNewSource.shortAr}
                </b>
                <span className="font-extrabold" style={{ color: t.good }}>
                  ({topOverallNewSource.periodNewStudents.toLocaleString()} {isEn ? 'students' : 'طالب'})
                </span>
              </div>
            )}
            {topDistributedNewSource && (
              <div
                className="px-3.5 py-2 rounded-xl border text-xs flex items-center gap-2"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}
              >
                <span className="font-bold" style={{ color: t.textMuted }}>
                  📦 {isEn ? 'Top Distributed:' : 'أعلى داتا موزعة للجدد:'}
                </span>
                <b style={{ color: t.accent }}>
                  {isEn ? topDistributedNewSource.unifiedId : topDistributedNewSource.shortAr}
                </b>
                <span className="font-extrabold" style={{ color: t.good }}>
                  ({topDistributedNewSource.periodNewStudents.toLocaleString()} • {topDistributedNewSource.periodNewPct}% New)
                </span>
              </div>
            )}
          </div>
        </div>
      </section>

      {/* =================================================================== */}
      {/* BLOCK 3: UNIFIED SOURCES TABLE + INTEGRATED TARGET CALCULATOR BAR   */}
      {/* =================================================================== */}
      <section
        className="p-5 md:p-6 rounded-[28px] border space-y-4"
        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
      >
        {/* Integrated Target Calculator Banner on Top of the Table */}
        <div
          className="p-4 rounded-2xl border flex flex-col lg:flex-row lg:items-center justify-between gap-4"
          style={{ backgroundColor: t.inputBg, borderColor: t.accent }}
        >
          <div className="flex items-center gap-3 flex-1 min-w-0">
            <div className="p-2.5 rounded-xl shrink-0" style={{ backgroundColor: t.accentSoft, color: t.accent }}>
              <Target size={20} />
            </div>
            <div>
              <h3 className="text-sm md:text-base font-extrabold" style={{ color: t.textPrimary }}>
                {isEn ? (
                  <>
                    Reverse Target Calculator: “How many leads are needed from each source to acquire{' '}
                    <span style={{ color: t.accent }}>{Number(targetNewStudents || 1000).toLocaleString()}</span> new students?”
                  </>
                ) : (
                  <>
                    حاسبة التارجت العكسية: «عشان أدخل{' '}
                    <span style={{ color: t.accent }}>{Number(targetNewStudents || 1000).toLocaleString()}</span> طالب جديد، محتاج أوزع داتا قد إيه من كل سورس؟»
                  </>
                )}
              </h3>
              <p className="text-xs mt-0.5" style={{ color: t.textSecondary }}>
                {isEn ? (
                  <>
                    Change the target below to instantly recalculate <b>Required Leads</b> and <b>Expected Revenue</b> per source.
                  </>
                ) : (
                  <>
                    غيّر الرقم هنا وهيتحدث عمود <b>«الليدز المطلوبة»</b> و<b>«الإيراد المتوقع»</b> في الجدول تحت فوراً لكل سورس.
                  </>
                )}
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            <div className="flex items-center gap-2 px-3 py-1.5 rounded-xl border" style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}>
              <span className="text-xs font-extrabold" style={{ color: t.textSecondary }}>
                {isEn ? 'Target Students:' : 'عدد الطلاب المطلوب:'}
              </span>
              <input
                type="number"
                min="10"
                step="100"
                value={targetNewStudents}
                onChange={(e) => setTargetNewStudents(Math.max(1, parseInt(e.target.value, 10) || 1000))}
                className="w-24 px-2 py-1 rounded-lg text-sm font-extrabold text-center border focus:outline-none"
                style={{ backgroundColor: t.inputBg, borderColor: t.accent, color: t.accent }}
              />
              {[500, 1000, 2000, 5000].map((preset) => (
                <button
                  key={preset}
                  type="button"
                  onClick={() => setTargetNewStudents(preset)}
                  className="px-2.5 py-1 rounded-lg text-xs font-extrabold cursor-pointer border transition-all"
                  style={{
                    backgroundColor: Number(targetNewStudents) === preset ? t.accent : t.inputBg,
                    borderColor: Number(targetNewStudents) === preset ? t.accent : t.cardBorder,
                    color: Number(targetNewStudents) === preset ? '#FCF9F6' : t.textSecondary
                  }}
                >
                  {preset.toLocaleString()}
                </button>
              ))}
            </div>

            <div className="flex items-center gap-1 p-1 rounded-xl border" style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}>
              <button
                type="button"
                onClick={() => setCrBasis('overall')}
                className="px-3 py-1 rounded-lg text-xs font-extrabold cursor-pointer transition-all"
                style={{
                  backgroundColor: crBasis === 'overall' ? t.good : 'transparent',
                  color: crBasis === 'overall' ? '#FCF9F6' : t.textSecondary
                }}
              >
                {isEn ? 'Overall Source CR' : 'على CR السورس العام'}
              </button>
              <button
                type="button"
                onClick={() => setCrBasis('cohort')}
                className="px-3 py-1 rounded-lg text-xs font-extrabold cursor-pointer transition-all"
                style={{
                  backgroundColor: crBasis === 'cohort' ? t.accent : 'transparent',
                  color: crBasis === 'cohort' ? '#FCF9F6' : t.textSecondary
                }}
              >
                {isEn ? 'Monthly Cohort CR' : 'على CR دفعة الشهر'}
              </button>
            </div>
          </div>
        </div>

        {/* Table Toolbar: View Mode Toggle (11 Unified vs 27 Raw) + Filters */}
        <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setViewMode('unified')}
              className="px-4 py-2.5 rounded-xl text-xs md:text-sm font-extrabold border flex items-center gap-2 cursor-pointer transition-all"
              style={{
                backgroundColor: viewMode === 'unified' ? t.accent : t.inputBg,
                borderColor: viewMode === 'unified' ? t.accent : t.cardBorder,
                color: viewMode === 'unified' ? '#FCF9F6' : t.textPrimary
              }}
            >
              <Layers size={16} />
              <span>{isEn ? `Unified Sources (${unifiedSources.length})` : `السورسات الموحدة (${unifiedSources.length} سورس)`}</span>
            </button>

            <button
              type="button"
              onClick={() => setViewMode('raw')}
              className="px-4 py-2.5 rounded-xl text-xs md:text-sm font-extrabold border flex items-center gap-2 cursor-pointer transition-all"
              style={{
                backgroundColor: viewMode === 'raw' ? t.accent : t.inputBg,
                borderColor: viewMode === 'raw' ? t.accent : t.cardBorder,
                color: viewMode === 'raw' ? '#FCF9F6' : t.textPrimary
              }}
            >
              <ListTree size={16} />
              <span>{isEn ? `All Raw Sources (${rawSources.length})` : `كل السورسات الأصلية (${rawSources.length} سورس فرعي)`}</span>
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {[
              { id: 'all', label: isEn ? 'All' : 'الكل' },
              { id: 'distributed', label: isEn ? '📦 Distributed Data' : '📦 داتا موزعة' },
              { id: 'self_coded', label: isEn ? '✍️ Self-Coded Sales' : '✍️ تكويد سيلز' }
            ].map((cf) => (
              <button
                key={cf.id}
                type="button"
                onClick={() => setCategoryFilter(cf.id)}
                className="px-3 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer"
                style={{
                  backgroundColor: categoryFilter === cf.id ? t.appliedBg : t.inputBg,
                  borderColor: categoryFilter === cf.id ? t.accent : t.cardBorder,
                  color: categoryFilter === cf.id ? t.accent : t.textSecondary
                }}
              >
                {cf.label}
              </button>
            ))}

            <select
              value={sortBy}
              onChange={(e) => setSortBy(e.target.value)}
              className="px-3 py-1.5 rounded-xl text-xs font-extrabold border focus:outline-none"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
            >
              <option value="periodNewStudents">{isEn ? 'Sort: Most New Students' : 'ترتيب بـ: أكتر طلاب New'}</option>
              <option value="overallCR">{isEn ? 'Sort: Highest CR%' : 'ترتيب بـ: أعلى تحويل (CR%)'}</option>
              <option value="totalLeads">{isEn ? 'Sort: Most Leads' : 'ترتيب بـ: أكبر عدد ليدز'}</option>
              <option value="overallAOV">{isEn ? 'Sort: Highest AOV' : 'ترتيب بـ: أعلى متوسط أوردر'}</option>
            </select>

            <div className="relative">
              <Search size={14} className={`absolute ${isEn ? 'left-3' : 'right-3'} top-1/2 -translate-y-1/2`} style={{ color: t.textMuted }} />
              <input
                type="text"
                placeholder={isEn ? 'Search source...' : 'ابحث عن سورس...'}
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                className={`${isEn ? 'pl-8 pr-3' : 'pr-8 pl-3'} py-1.5 rounded-xl text-xs border focus:outline-none w-40`}
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              />
            </div>
          </div>
        </div>

        {/* Clean, Spacious Table */}
        <div className="overflow-x-auto rounded-2xl border" style={{ borderColor: t.cardBorder }}>
          <table className={`w-full ${isEn ? 'text-left' : 'text-right'} border-collapse`}>
            <thead>
              {/* Group Section Header */}
              <tr
                className="text-xs font-extrabold border-b"
                style={{ backgroundColor: t.pageBg, borderColor: t.cardBorder }}
              >
                <th colSpan={3} className={`py-2.5 px-3 ${isEn ? 'border-r' : 'border-l'}`} style={{ borderColor: t.cardBorder, color: t.textSecondary }}>
                  {isEn ? '1. Source & Data Volume' : '1. السورس وحجم الداتا'}
                </th>
                <th colSpan={3} className={`py-2.5 px-3 ${isEn ? 'border-r' : 'border-l'} text-center`} style={{ borderColor: t.cardBorder, color: t.teal }}>
                  {isEn ? '2. Overall Source Efficiency (CR% & AOV)' : '2. الكفاءة العامة للسورس (CR% & AOV)'}
                </th>
                <th colSpan={3} className={`py-2.5 px-3 ${isEn ? 'border-r' : 'border-l'} text-center`} style={{ borderColor: t.cardBorder, color: t.good }}>
                  {isEn ? '3. Selected Period Students (New vs Renewal)' : '3. طلاب الشهر المحدد (New vs Renewal)'}
                </th>
                <th colSpan={2} className="py-2.5 px-3 text-center" style={{ color: t.accent }}>
                  {isEn
                    ? `4. Required for ${Number(targetNewStudents || 1000).toLocaleString()} New Students`
                    : `4. المطلوب لإدخال ${Number(targetNewStudents || 1000).toLocaleString()} طالب جديد`}
                </th>
              </tr>

              {/* Column Titles */}
              <tr
                className="text-xs font-extrabold"
                style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}
              >
                <th className="py-3.5 px-3 w-10">#</th>
                <th className="py-3.5 px-3">
                  {renderThWithTip(
                    isEn ? 'Source Name' : 'اسم السورس',
                    isEn ? 'Unified or Raw Source Name' : 'اسم السورس الموحد أو الفرعي',
                    isEn ? 'The lead acquisition source from the CRM sheet (click a unified source to expand raw sources).' : 'المصدر الذي جاء منه رقم الطالب في شيت الليدز (اضغط على السورس الموحد لفتح فروعه).'
                  )}
                </th>
                <th className={`py-3.5 px-3 ${isEn ? 'border-r' : 'border-l'}`} style={{ borderColor: t.cardBorder }}>
                  {renderThWithTip(
                    isEn ? 'Total Leads' : 'إجمالي الليدز',
                    isEn ? 'Total Unique Lead Phones' : 'إجمالي أرقام الليدز في السورس',
                    isEn ? 'Count of unique student phone numbers registered under this source in the CRM Leads sheet.' : 'عدد أرقام الطلاب الفريدة المسجلة تحت هذا السورس في شيت الليدز.'
                  )}
                </th>
                <th className="py-3.5 px-3">
                  {renderThWithTip(
                    isEn ? 'Subscribers' : 'المشتركين',
                    isEn ? 'Total Subscribed Students' : 'إجمالي الطلاب المشتركين من السورس',
                    isEn ? 'Number of students who actually paid in the Subscriptions sheet (matched via Student or Parent Phone).' : 'عدد الطلاب الذين اشتركوا فعلياً في شيت البايمنت (سواء برقم الطالب Student Phone أو رقم ولي الأمر Parent Phone).'
                  )}
                </th>
                <th className="py-3.5 px-3">
                  {renderThWithTip(
                    isEn ? 'Conv. Rate (CR%)' : 'نسبة التحويل (CR%)',
                    isEn ? 'Source Conversion Rate %' : 'معدل تحويل السورس (Conversion Rate %)',
                    isEn ? 'Percentage of leads under this source who actually subscribed and paid.' : 'نسبة الطلاب الذين اشتركوا ودفعوا فعلياً من إجمالي الليدز المسجلة في هذا السورس.',
                    isEn ? 'CR% = (Subscribers ÷ Total Source Leads) × 100' : 'CR% = (عدد المشتركين من السورس ÷ إجمالي ليدز السورس) × 100'
                  )}
                </th>
                <th className={`py-3.5 px-3 ${isEn ? 'border-r' : 'border-l'}`} style={{ borderColor: t.cardBorder }}>
                  {renderThWithTip(
                    isEn ? 'ARPU / AOV' : 'متوسط الطالب / الأوردر',
                    isEn ? 'ARPU & Average Order Value (AOV)' : 'متوسط فاتورة الطالب (ARPU) ومتوسط الأوردر (AOV)',
                    isEn ? 'ARPU is average total spend per student; AOV is average value per single payment transaction.' : 'ARPU هو متوسط إجمالي ما يدفعه الطالب الواحد، و AOV هو متوسط قيمة عملية الدفع الواحدة في هذا السورس.',
                    isEn ? 'ARPU = Total Source Revenue ÷ Subscribed Students' : 'ARPU = إجمالي إيراد السورس ÷ عدد طلابه المشتركين'
                  )}
                </th>
                <th className="py-3.5 px-3">
                  {renderThWithTip(
                    isEn ? '🟢 New Students' : '🟢 طلاب جُدد (New)',
                    isEn ? 'First-time Students in Selected Period' : 'طلاب جُدد لأول مرة في الشهر المحدد',
                    isEn ? 'Students from this source making their very first subscription ever during the selected period.' : 'عدد الطلاب التابعين لهذا السورس الذين اشتركوا لأول مرة في تاريخهم خلال الشهر المحدد.'
                  )}
                </th>
                <th className="py-3.5 px-3">
                  {renderThWithTip(
                    isEn ? '🔵 Renewal Students' : '🔵 طلاب تجديد (Renewal)',
                    isEn ? 'Returning Students in Selected Period' : 'طلاب تجديد في الشهر المحدد',
                    isEn ? 'Students from this source who subscribed in earlier cycles and renewed during the selected period.' : 'عدد الطلاب التابعين لهذا السورس الذين كان لهم اشتراك في شهور سابقة وجددوا اشتراكهم في الشهر المحدد.'
                  )}
                </th>
                <th className={`py-3.5 px-3 ${isEn ? 'border-r' : 'border-l'}`} style={{ borderColor: t.cardBorder }}>
                  {renderThWithTip(
                    isEn ? 'New Share %' : 'نسبة الجدد بالشهر',
                    isEn ? 'New vs Renewal Share in Period' : 'نسبة الطلاب الجدد مقابل التجديد داخل السورس',
                    isEn ? 'Shows whether this source brings mostly fresh new students or renewals in the selected period.' : 'توضح هل هذا السورس يضخ طلاباً جدداً للشركة في هذا الشهر أم أغلبه تجديدات.',
                    isEn ? '(Period New Students ÷ Period Total Students) × 100' : '(طلاب السورس الجدد في الشهر ÷ إجمالي مشتركين السورس في الشهر) × 100'
                  )}
                </th>
                <th className="py-3.5 px-3">
                  {renderThWithTip(
                    isEn ? 'Required Leads' : 'الليدز المطلوب توزيعها',
                    isEn ? 'Reverse Target Calculator (Required Leads)' : 'حاسبة التارجت العكسية (الليدز المطلوبة)',
                    isEn ? 'Number of leads needed from this source to hit your target number of new students.' : 'عدد الليدز المطلوب توفيرها وتوزيعها على السيلز من هذا السورس لتحقيق عدد الطلاب الجدد المطلوب في الحاسبة.',
                    isEn ? 'Required Leads = Target New Students ÷ (CR% ÷ 100)' : 'الليدز المطلوبة = عدد الطلاب الجدد المطلوب ÷ (CR% ÷ 100)'
                  )}
                </th>
                <th className="py-3.5 px-3">
                  {renderThWithTip(
                    isEn ? 'Expected Revenue' : 'الإيراد المتوقع',
                    isEn ? 'Projected Target Revenue' : 'الإيراد المتوقع من التارجت',
                    isEn ? 'Expected revenue when hitting the target new students based on this source’s ARPU.' : 'المبلغ المتوقع تحصيله عند تحقيق عدد الطلاب الجدد المطلوب من هذا السورس بناءً على متوسط فاتورة الطالب (ARPU) في السورس.',
                    isEn ? 'Expected Revenue = Target Students × Source ARPU' : 'الإيراد المتوقع = عدد الطلاب المطلوب × متوسط فاتورة الطالب (ARPU)'
                  )}
                </th>
              </tr>
            </thead>

            <tbody className="text-xs md:text-sm">
              {activeRows.map((row, idx) => {
                const isExpanded = viewMode === 'unified' && expandedGroups[row.unifiedId];
                const hasSubSources = viewMode === 'unified' && row.subSources && row.subSources.length > 1;
                const calc = getLeadsNeeded(row);
                const isDist = row.category === 'distributed';

                return (
                  <React.Fragment key={row.unifiedId + '_' + row.rawSource}>
                    <tr
                      onClick={() => hasSubSources && toggleExpandGroup(row.unifiedId)}
                      className={`border-b transition-colors ${hasSubSources ? 'cursor-pointer hover:opacity-95' : ''}`}
                      style={{
                        backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                        borderColor: t.cardBorder,
                        color: t.textPrimary
                      }}
                    >
                      <td className="py-4 px-3 font-extrabold" style={{ color: t.categoryLabel }}>
                        {idx + 1}
                      </td>

                      {/* Source Name */}
                      <td className="py-4 px-3">
                        <div className="flex items-center justify-between gap-2">
                          <div>
                            <div className="flex items-center gap-2 flex-wrap">
                              <span className="font-extrabold text-sm md:text-base" style={{ color: t.textPrimary }}>
                                {viewMode === 'unified' ? row.shortAr : row.rawSource}
                              </span>
                              <span
                                className="px-2 py-0.5 rounded-md text-[10px] font-bold"
                                style={{
                                  backgroundColor: isDist ? t.tealSoft : t.amberSoft,
                                  color: isDist ? t.teal : t.amber
                                }}
                              >
                                {isDist ? '📦 داتا موزعة' : '✍️ تكويد سيلز'}
                              </span>
                            </div>
                            {viewMode === 'raw' && (
                              <span className="text-[11px] block mt-0.5" style={{ color: t.textMuted }}>
                                المجموعة: {row.shortAr}
                              </span>
                            )}
                          </div>

                          {hasSubSources && (
                            <span
                              className="px-2.5 py-1 rounded-lg border text-[11px] font-extrabold flex items-center gap-1 shrink-0"
                              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.accent }}
                            >
                              <span>{row.subSources.length} فروع</span>
                              {isExpanded ? <ChevronUp size={13} /> : <ChevronDown size={13} />}
                            </span>
                          )}
                        </div>
                      </td>

                      {/* Total Leads */}
                      <td className="py-4 px-3 font-extrabold text-sm border-l" style={{ borderColor: t.cardBorder }}>
                        {row.totalLeads.toLocaleString()}
                      </td>

                      {/* All-Time Subscribed */}
                      <td className="py-4 px-3 font-bold">
                        <div>{row.allTimeSubStudents.toLocaleString()} طالب</div>
                      </td>

                      {/* CR % */}
                      <td className="py-4 px-3">
                        <span
                          className="px-3 py-1 rounded-full text-xs font-extrabold inline-block"
                          style={{
                            backgroundColor: row.overallCR >= 15 ? t.goodSoft : t.amberSoft,
                            color: row.overallCR >= 15 ? t.good : t.amber
                          }}
                        >
                          {row.overallCR}%
                        </span>
                      </td>

                      {/* ARPU / AOV */}
                      <td className="py-4 px-3 border-l" style={{ borderColor: t.cardBorder }}>
                        <div className="font-extrabold" style={{ color: t.textPrimary }}>
                          {fmtInt(row.overallARPU)} ج <span className="text-[11px] font-normal" style={{ color: t.textMuted }}>للطالب</span>
                        </div>
                        <div className="text-[11px] font-semibold" style={{ color: t.textMuted }}>
                          الأوردر (AOV): {fmtInt(row.overallAOV)} ج
                        </div>
                      </td>

                      {/* Period NEW Students */}
                      <td className="py-4 px-3">
                        <span className="font-extrabold text-base" style={{ color: t.good }}>
                          {row.periodNewStudents.toLocaleString()}
                        </span>
                        <span className="text-xs mr-1 font-bold" style={{ color: t.textSecondary }}>طالب</span>
                      </td>

                      {/* Period RENEWAL Students */}
                      <td className="py-4 px-3">
                        <span className="font-extrabold text-base" style={{ color: t.teal }}>
                          {row.periodRenewalStudents.toLocaleString()}
                        </span>
                        <span className="text-xs mr-1 font-bold" style={{ color: t.textSecondary }}>طالب</span>
                      </td>

                      {/* Period New % Visual Bar */}
                      <td className="py-4 px-3 border-l" style={{ borderColor: t.cardBorder }}>
                        <div className="flex items-center justify-between text-xs font-extrabold mb-1 w-28">
                          <span style={{ color: t.good }}>{row.periodNewPct}% جُدد</span>
                        </div>
                        <div className="w-28 h-2 rounded-full overflow-hidden flex" style={{ backgroundColor: t.inputBg }}>
                          <div style={{ width: `${row.periodNewPct}%`, backgroundColor: t.good }} />
                          <div style={{ width: `${row.periodRenewalPct}%`, backgroundColor: t.teal }} />
                        </div>
                      </td>

                      {/* Leads Needed for Target */}
                      <td className="py-4 px-3">
                        {calc.leadsNeeded > 0 ? (
                          <span
                            className="px-3.5 py-1.5 rounded-xl text-sm font-extrabold inline-block border"
                            style={{
                              backgroundColor: t.appliedBg,
                              borderColor: t.accent,
                              color: t.accent
                            }}
                          >
                            {calc.leadsNeeded.toLocaleString()} ليد
                          </span>
                        ) : (
                          <span style={{ color: t.textMuted }}>—</span>
                        )}
                      </td>

                      {/* Expected Revenue */}
                      <td className="py-4 px-3 font-extrabold text-sm" style={{ color: t.good }}>
                        {calc.expectedRev > 0 ? `${fmtInt(calc.expectedRev)} ج` : '—'}
                      </td>
                    </tr>

                    {/* Expanded Sub-Sources Rows */}
                    {isExpanded &&
                      row.subSources.map((sub, sIdx) => {
                        const subCalc = getLeadsNeeded(sub);
                        return (
                          <tr
                            key={`sub_${row.unifiedId}_${sub.rawSource}`}
                            className="border-b text-xs"
                            style={{
                              backgroundColor: t.inputBg,
                              borderColor: t.cardBorder,
                              color: t.textSecondary
                            }}
                          >
                            <td className="py-2.5 px-3 text-center font-mono text-[11px]" style={{ color: t.textMuted }}>
                              {idx + 1}.{sIdx + 1}
                            </td>
                            <td className="py-2.5 px-3 pr-7 font-bold" style={{ color: t.accent }}>
                              ↳ <span className="font-mono">{sub.rawSource}</span>
                            </td>
                            <td className="py-2.5 px-3 font-bold border-l" style={{ borderColor: t.cardBorder }}>
                              {sub.totalLeads.toLocaleString()}
                            </td>
                            <td className="py-2.5 px-3">{sub.allTimeSubStudents.toLocaleString()} طالب</td>
                            <td className="py-2.5 px-3 font-extrabold" style={{ color: t.good }}>
                              {sub.overallCR}%
                            </td>
                            <td className="py-2.5 px-3 border-l" style={{ borderColor: t.cardBorder }}>
                              {fmtInt(sub.overallARPU)} ج / الأوردر {fmtInt(sub.overallAOV)} ج
                            </td>
                            <td className="py-2.5 px-3 font-extrabold" style={{ color: t.good }}>
                              {sub.periodNewStudents.toLocaleString()} طالب
                            </td>
                            <td className="py-2.5 px-3 font-bold" style={{ color: t.teal }}>
                              {sub.periodRenewalStudents.toLocaleString()} طالب
                            </td>
                            <td className="py-2.5 px-3 font-bold border-l" style={{ borderColor: t.cardBorder }}>
                              {sub.periodNewPct}% جُدد
                            </td>
                            <td className="py-2.5 px-3 font-extrabold" style={{ color: t.accent }}>
                              {subCalc.leadsNeeded > 0 ? `${subCalc.leadsNeeded.toLocaleString()} ليد` : '—'}
                            </td>
                            <td className="py-2.5 px-3 font-bold" style={{ color: t.good }}>
                              {subCalc.expectedRev > 0 ? `${fmtInt(subCalc.expectedRev)} ج` : '—'}
                            </td>
                          </tr>
                        );
                      })}
                  </React.Fragment>
                );
              })}

              {/* Unmatched Row at bottom */}
              {unmatchedStats.periodTotalStudents > 0 && categoryFilter === 'all' && !searchQuery && (
                <tr
                  className="border-t-2 font-bold"
                  style={{
                    backgroundColor: t.pageBg,
                    borderColor: t.accent,
                    color: t.textSecondary
                  }}
                >
                  <td className="py-3.5 px-3">—</td>
                  <td className="py-3.5 px-3">
                    <span className="font-extrabold" style={{ color: t.textPrimary }}>
                      طلاب اشتركوا مباشرةً (غير مسجلين في شيت الليدز)
                    </span>
                  </td>
                  <td className="py-3.5 px-3 border-l" style={{ borderColor: t.cardBorder }}>—</td>
                  <td className="py-3.5 px-3">{unmatchedStats.allTimeSubStudents.toLocaleString()} طالب</td>
                  <td className="py-3.5 px-3">—</td>
                  <td className="py-3.5 px-3 border-l" style={{ borderColor: t.cardBorder }}>
                    {fmtInt(unmatchedStats.overallARPU)} ج / الأوردر {fmtInt(unmatchedStats.overallAOV)} ج
                  </td>
                  <td className="py-3.5 px-3 font-extrabold" style={{ color: t.good }}>
                    {unmatchedStats.periodNewStudents.toLocaleString()} طالب
                  </td>
                  <td className="py-3.5 px-3 font-bold" style={{ color: t.teal }}>
                    {unmatchedStats.periodRenewalStudents.toLocaleString()} طالب
                  </td>
                  <td className="py-3.5 px-3 border-l" style={{ borderColor: t.cardBorder }}>
                    {unmatchedStats.periodNewPct}% جُدد
                  </td>
                  <td className="py-3.5 px-3">—</td>
                  <td className="py-3.5 px-3">—</td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  );
}
