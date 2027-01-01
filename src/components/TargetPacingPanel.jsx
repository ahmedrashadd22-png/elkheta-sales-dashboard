import React, { useState, useMemo } from 'react';
import XLSX from 'xlsx-js-style';
import {
  Target,
  TrendingUp,
  TrendingDown,
  AlertTriangle,
  CheckCircle2,
  Clock,
  Sliders,
  Copy,
  Check,
  Download,
  Eye,
  Sparkles,
  Search,
  Edit3,
  Save,
  RotateCcw,
  X,
  BarChart3,
  Flame,
  ShieldAlert,
  Calendar
} from 'lucide-react';
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  ReferenceLine,
  Cell,
  ResponsiveContainer
} from 'recharts';

export default function TargetPacingPanel({
  pacing,
  benchmarks,
  targetConfig,
  onConfigDraftChange,
  onSaveConfigToCloud,
  savingConfig,
  configSaveMsg,
  onInspectAgent,
  onSelectCycle,
  onOpenUploadModal,
  activeSalesOnly = true,
  onToggleActiveSalesOnly,
  availableMonths = [],
  startDate,
  endDate,
  t,
  darkMode,
  lang = 'ar',
  tipProps
}) {
  const isEn = lang === 'en';
  const cur = isEn ? 'EGP' : 'ج';
  const unitLabel = pacing?.isPointsMode ? (isEn ? 'pts' : 'نقطة') : cur;

  const [statusFilter, setStatusFilter] = useState('all'); // 'all' | 'coaching' | 'follow_up' | 'on_track'
  const [sortBy, setSortBy] = useState('pacing_asc'); // 'pacing_asc' | 'pacing_desc' | 'gap_desc' | 'vs_avg_desc' | 'attainment_desc'
  const [search, setSearch] = useState('');
  const [hideZeroSales, setHideZeroSales] = useState(true);
  const [showSettings, setShowSettings] = useState(false);
  const [showVisualChart, setShowVisualChart] = useState(true);
  const [chartFocus, setChartFocus] = useState('lagging'); // 'lagging' | 'leading'
  const [copiedReport, setCopiedReport] = useState(false);
  const [editingRepId, setEditingRepId] = useState(null);
  const [repCustomDraft, setRepCustomDraft] = useState({ tier: 'A', value: '', workingDays: '' });

  if (!pacing) return null;

  const {
    summary,
    teamBenchmarks,
    effectiveTiers,
    totalWorkingDays,
    elapsedWorkingDays,
    autoElapsedWorkingDays,
    paceRatioPct,
    isAllTime,
    cycleStatus,
    currentCycle,
    hasCurrentCycleData,
    latestUploadedDate,
    isSimulatedPace,
    hasDirectory,
    excludedCounts,
    monthsCountInPeriod,
    peakMonth
  } = pacing;

  const isLiveCurrent = cycleStatus === 'live_current';
  const isEmptyCurrent = cycleStatus === 'empty_current';
  const isCompletedPast = cycleStatus === 'completed_past';
  const latestWithDataMonth = (availableMonths || []).find((m) => (m.count || 0) > 0) || null;

  // Dynamic honest labels so completed historical cycles NEVER claim "Until Today"!
  const paceColumnTitle = isLiveCurrent
    ? isEn ? 'To-Date Pace %' : 'تحقيق اليوم %'
    : isSimulatedPace
    ? isEn ? `Sim Pace (D${elapsedWorkingDays}) %` : `محاكاة يوم ${elapsedWorkingDays} %`
    : isEn ? 'Cycle Attainment %' : 'تحقيق الدورة %';

  const expectedLabelShort = isLiveCurrent
    ? isEn ? 'Expected To-Date / Rep' : 'المفروض لحد اليوم / سيلز'
    : isSimulatedPace
    ? isEn ? `Simulated Target (D${elapsedWorkingDays}/${totalWorkingDays})` : `المتوقع (محاكاة يوم ${elapsedWorkingDays}/${totalWorkingDays})`
    : isEn ? 'Full Cycle Target / Rep' : 'تارجت الدورة الكامل / سيلز';

  const gaugeSubLabel = isLiveCurrent
    ? isEn ? 'To-Date Pace' : 'تحقيق اليوم'
    : isSimulatedPace
    ? isEn ? `Sim Day ${elapsedWorkingDays}` : `محاكاة يوم ${elapsedWorkingDays}`
    : isEn ? 'Cycle Result' : 'تحقيق الدورة';

  const fmtVal = (v) => {
    const num = Number(v) || 0;
    if (pacing.isPointsMode) {
      return Number.isInteger(num) ? num.toLocaleString() : num.toFixed(1);
    }
    return Math.round(num).toLocaleString();
  };

  // Filtered & sorted rows
  const baseRows = useMemo(() => {
    return (pacing.items || []).filter((item) => {
      if (hideZeroSales && (Number(item.Total_Orders) || 0) === 0) return false;
      return true;
    });
  }, [pacing.items, hideZeroSales]);

  // Dynamic status counts & radial gauge reflecting hideZeroSales toggle cleanly
  const visibleCounts = useMemo(() => {
    let onTrack = 0;
    let followUp = 0;
    let coaching = 0;
    let sumActual = 0;
    let sumExpected = 0;
    for (let i = 0; i < baseRows.length; i++) {
      const r = baseRows[i];
      sumActual += Number(r.actualValue) || 0;
      sumExpected += Number(r.expectedToDate) || 0;
      if (r.status === 'on_track') onTrack += 1;
      else if (r.status === 'follow_up') followUp += 1;
      else coaching += 1;
    }
    const total = baseRows.length || 1;
    const overallPacingPct = sumExpected > 0 ? Math.round((sumActual / sumExpected) * 1000) / 10 : 0;
    return {
      total: baseRows.length,
      onTrack,
      followUp,
      coaching,
      onTrackPct: Math.round((onTrack / total) * 1000) / 10,
      followUpPct: Math.round((followUp / total) * 1000) / 10,
      coachingPct: Math.round((coaching / total) * 1000) / 10,
      overallPacingPct
    };
  }, [baseRows]);

  const displayedRows = useMemo(() => {
    const q = search.trim().toLowerCase();
    const filtered = baseRows.filter((item) => {
      if (statusFilter !== 'all' && item.status !== statusFilter) return false;
      if (!q) return true;
      return (
        String(item.employeeName || '').toLowerCase().includes(q) ||
        String(item.employeeId || '').toLowerCase().includes(q) ||
        (item.primaryReason &&
          (item.primaryReason.labelAr.toLowerCase().includes(q) ||
            item.primaryReason.labelEn.toLowerCase().includes(q)))
      );
    });

    const copy = [...filtered];
    if (sortBy === 'pacing_asc') {
      copy.sort((a, b) => a.pacingPct - b.pacingPct || b.gapValue - a.gapValue);
    } else if (sortBy === 'pacing_desc') {
      copy.sort((a, b) => b.pacingPct - a.pacingPct || b.actualValue - a.actualValue);
    } else if (sortBy === 'gap_desc') {
      copy.sort((a, b) => b.gapValue - a.gapValue || a.pacingPct - b.pacingPct);
    } else if (sortBy === 'vs_avg_desc') {
      copy.sort((a, b) => b.vsTeamAvgPct - a.vsTeamAvgPct);
    } else if (sortBy === 'attainment_desc') {
      copy.sort((a, b) => b.attainmentPct - a.attainmentPct);
    }
    return copy;
  }, [baseRows, statusFilter, search, sortBy]);

  // Chart data (15 lagging reps with highest gap, or top 15 leading reps)
  const chartData = useMemo(() => {
    const pool = [...baseRows];
    if (chartFocus === 'lagging') {
      pool.sort((a, b) => a.pacingPct - b.pacingPct || b.gapValue - a.gapValue);
    } else {
      pool.sort((a, b) => b.pacingPct - a.pacingPct || b.actualValue - a.actualValue);
    }
    return pool.slice(0, 15).map((r) => ({
      name: (r.employeeName || r.employeeId).split(' ').slice(0, 2).join(' '),
      fullName: r.employeeName || r.employeeId,
      actual: r.actualValue,
      expected: r.expectedToDate,
      pacingPct: r.pacingPct,
      status: r.status
    }));
  }, [baseRows, chartFocus]);

  const refExpectedLine = useMemo(() => {
    const activeTierTarget = effectiveTiers[targetConfig.activeTier] || effectiveTiers.A;
    return Math.round(activeTierTarget * monthsCountInPeriod * pacing.paceRatio * 10) / 10;
  }, [effectiveTiers, targetConfig.activeTier, monthsCountInPeriod, pacing.paceRatio]);

  // Radial SVG Gauge Geometry
  const gaugeRadius = 56;
  const gaugeCircumference = 2 * Math.PI * gaugeRadius;
  const activeOverallPacingPct = visibleCounts.overallPacingPct;
  const clampedGaugePct = Math.min(100, Math.max(0, activeOverallPacingPct));
  const gaugeOffset = gaugeCircumference * (1 - clampedGaugePct / 100);
  const gaugeColor =
    activeOverallPacingPct >= targetConfig.onTrackThreshold
      ? t.good
      : activeOverallPacingPct >= targetConfig.followUpThreshold
      ? t.amber
      : t.berry;

  // Build professional copy-ready daily follow-up report (ZERO personal names)
  const handleCopyDailyReport = async () => {
    const priorityRows = baseRows
      .filter((r) => r.status === 'coaching' || r.status === 'follow_up')
      .sort((a, b) => a.pacingPct - b.pacingPct);

    const periodText =
      startDate || endDate
        ? `${startDate || 'Start'} → ${endDate || 'End'}`
        : isEn
        ? 'All Cycles'
        : 'كل الفترات';

    const headerLines = isEn
      ? [
          isLiveCurrent
            ? `🎯 Daily Target Pacing & Coaching Priority Report (Live Cycle)`
            : `📁 Cycle Target Review & Coaching Priority Report (Completed Cycle)`,
          `📅 Period: ${periodText} | Working Days: ${elapsedWorkingDays} / ${totalWorkingDays} (${paceRatioPct}%)`,
          `⚙️ Target (Stage ${targetConfig.activeTier}): ${fmtVal(effectiveTiers[targetConfig.activeTier])} ${unitLabel} | 1 Pt = ${targetConfig.egpPerPoint} EGP`,
          `📊 Team Attainment: ${activeOverallPacingPct}% | 🟢 On Track: ${visibleCounts.onTrack} | 🟡 Follow-up: ${visibleCounts.followUp} | 🔴 Coaching Priority: ${visibleCounts.coaching}`,
          `━━━━━━━━━━━━━━━━━━━━`
        ]
      : [
          isLiveCurrent
            ? `🎯 تقرير متابعة الأداء والتارجت اليومي (الدورة الحالية الجارية)`
            : `📁 تقرير مراجعة تارجت وفجوات الدورة (${periodText} — دورة منتهية)`,
          `📅 الفترة: ${periodText} | أيام العمل: ${elapsedWorkingDays} من ${totalWorkingDays} (${paceRatioPct}%)`,
          `⚙️ التارجت (المستوى ${targetConfig.activeTier}): ${fmtVal(effectiveTiers[targetConfig.activeTier])} ${unitLabel} | معامل النقطة: ${targetConfig.egpPerPoint} ج`,
          `📊 إجمالي التحقيق: ${activeOverallPacingPct}% | 🟢 على المسار: ${visibleCounts.onTrack} | 🟡 متابعة: ${visibleCounts.followUp} | 🔴 أولوية كوتشينج: ${visibleCounts.coaching}`,
          `━━━━━━━━━━━━━━━━━━━━`
        ];

    const bodyLines = priorityRows.slice(0, 25).map((r, idx) => {
      const icon = r.status === 'coaching' ? '🔴' : '🟡';
      const reasonTxt = r.primaryReason
        ? isEn
          ? `${r.primaryReason.labelEn} (${r.primaryReason.detailEn})`
          : `${r.primaryReason.labelAr} (${r.primaryReason.detailAr})`
        : '-';
      return isEn
        ? `${idx + 1}. ${icon} ${r.employeeName} — Pacing: ${r.pacingPct}% | Gap: -${fmtVal(Math.max(0, r.gapValue))} ${unitLabel} | vs Avg: ${r.vsTeamAvgPct > 0 ? '+' : ''}${r.vsTeamAvgPct}% | Cause: ${reasonTxt}`
        : `${idx + 1}. ${icon} ${r.employeeName} — التحقيق: ${r.pacingPct}% | الفجوة: -${fmtVal(Math.max(0, r.gapValue))} ${unitLabel} | عن المتوسط: ${r.vsTeamAvgPct > 0 ? '+' : ''}${r.vsTeamAvgPct}% | السبب: ${reasonTxt}`;
    });

    if (priorityRows.length > 25) {
      bodyLines.push(
        isEn
          ? `... and ${priorityRows.length - 25} more reps (see exported Excel sheet).`
          : `... وعدد ${priorityRows.length - 25} موظف آخرين في شيت المتابعة (Excel).`
      );
    }

    const fullText = [...headerLines, ...bodyLines].join('\n');
    try {
      await navigator.clipboard.writeText(fullText);
      setCopiedReport(true);
      setTimeout(() => setCopiedReport(false), 2600);
    } catch (_) {
      const ta = document.createElement('textarea');
      ta.value = fullText;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      document.body.removeChild(ta);
      setCopiedReport(true);
      setTimeout(() => setCopiedReport(false), 2600);
    }
  };

  // Styled Excel Export (2 sheets: Full Pacing + Coaching Priority Queue)
  const handleExportPacingExcel = () => {
    const wb = XLSX.utils.book_new();
    const statusLabel = (st) =>
      st === 'on_track'
        ? isEn ? 'On Track' : 'على المسار'
        : st === 'follow_up'
        ? isEn ? 'Needs Follow-up' : 'يحتاج متابعة'
        : isEn ? 'Coaching Priority' : 'أولوية كوتشينج';

    const buildRows = (list) =>
      list.map((r, idx) => ({
        '#': idx + 1,
        'موظف السيلز': r.employeeName,
        'كود الموظف': r.employeeId,
        'الحالة': statusLabel(r.status),
        'المستوى المستهدف': r.assignedTier,
        [`المحقق (${unitLabel})`]: r.actualValue,
        [`المتوقع حتى اليوم (${unitLabel})`]: r.expectedToDate,
        [`التارجت الكلي (${unitLabel})`]: r.periodTarget,
        'نسبة الـ Pacing اليومية %': `${r.pacingPct}%`,
        'نسبة التارجت الكلي %': `${r.attainmentPct}%`,
        [`الفجوة / الفائض (${unitLabel})`]: r.gapValue > 0 ? -r.gapValue : Math.abs(r.gapValue),
        'مقارنة بمتوسط السيلز %': `${r.vsTeamAvgPct > 0 ? '+' : ''}${r.vsTeamAvgPct}%`,
        'المرحلة المحققة (A/B/C)': r.stageReached,
        'عدد الليدز': r.Total_Leads,
        'معدل تحويل الطلاب CR%': `${r.Student_CR ?? r.Conversion_Rate}%`,
        'متوسط الأوردر AOV (ج)': Math.round(r.AOV || 0),
        'نسبة الباقات %': `${r.Bundle_Pct || 0}%`,
        'نقاط القوة / الأسباب الظاهرة':
          r.status === 'on_track'
            ? (r.strengths || []).map((x) => `${x.labelAr} (${x.detailAr})`).join(' | ') || 'أداء متوازن على المسار'
            : (r.reasons || []).map((x) => `${x.labelAr} (${x.detailAr})`).join(' | ') || 'أداء مستقر'
      }));

    const styleSheet = (rowsList, titleText) => {
      const safe = rowsList.length > 0 ? rowsList : [{ 'ملاحظة': 'لا توجد بيانات في هذا الفلتر' }];
      const headers = Object.keys(safe[0]);
      const aoa = [
        [titleText, ...Array(Math.max(0, headers.length - 1)).fill('')],
        headers,
        ...safe.map((obj) => headers.map((h) => obj[h]))
      ];
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!views'] = [{ rightToLeft: true }];
      ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: Math.max(0, headers.length - 1) } }];
      ws['!rows'] = [{ hpt: 30 }, { hpt: 28 }, ...safe.map(() => ({ hpt: 24 }))];
      ws['!cols'] = headers.map((h, i) => ({
        wch: i === 0 ? 6 : i === headers.length - 1 ? 56 : i === 1 ? 26 : 18
      }));

      for (let c = 0; c < headers.length; c++) {
        const tRef = XLSX.utils.encode_cell({ r: 0, c });
        if (!ws[tRef]) ws[tRef] = { t: 's', v: '' };
        ws[tRef].s = {
          fill: { fgColor: { rgb: '2C2520' } },
          font: { name: 'Tahoma', sz: 12, bold: true, color: { rgb: 'FAF6F0' } },
          alignment: { horizontal: 'center', vertical: 'center' }
        };
        const hRef = XLSX.utils.encode_cell({ r: 1, c });
        if (ws[hRef]) {
          ws[hRef].s = {
            fill: { fgColor: { rgb: 'B85A34' } },
            font: { name: 'Tahoma', sz: 10, bold: true, color: { rgb: 'FAF6F0' } },
            alignment: { horizontal: 'center', vertical: 'center', wrapText: true }
          };
        }
      }
      for (let rIdx = 0; rIdx < safe.length; rIdx++) {
        const rowNum = rIdx + 2;
        const stVal = safe[rIdx]['الحالة'];
        for (let c = 0; c < headers.length; c++) {
          const ref = XLSX.utils.encode_cell({ r: rowNum, c });
          if (!ws[ref]) continue;
          let fillRgb = rIdx % 2 === 0 ? 'FDFBF7' : 'F4EFE7';
          let fontRgb = '1E1A17';
          let bold = c === 1 || c === 3 || c === 8;
          if (c === 3) {
            if (stVal === 'أولوية كوتشينج' || stVal === 'Coaching Priority') {
              fillRgb = 'FBEAEA';
              fontRgb = 'A44160';
            } else if (stVal === 'يحتاج متابعة' || stVal === 'Needs Follow-up') {
              fillRgb = 'FDF3E2';
              fontRgb = 'B9741D';
            } else {
              fillRgb = 'E9F5EE';
              fontRgb = '1F7A54';
            }
          }
          ws[ref].s = {
            fill: { fgColor: { rgb: fillRgb } },
            font: { name: 'Tahoma', sz: 10, bold, color: { rgb: fontRgb } },
            alignment: { horizontal: typeof ws[ref].v === 'number' ? 'center' : 'right', vertical: 'center', wrapText: true }
          };
        }
      }
      return ws;
    };

    const periodTag = startDate || endDate ? `${startDate || 'Start'}_to_${endDate || 'End'}` : 'All_Cycles';
    const coachingOnly = baseRows
      .filter((r) => r.status !== 'on_track')
      .sort((a, b) => a.pacingPct - b.pacingPct);

    XLSX.utils.book_append_sheet(
      wb,
      styleSheet(
        buildRows(coachingOnly),
        `قائمة أولوية الكوتشينج والمتابعة | يوم عمل ${elapsedWorkingDays}/${totalWorkingDays} | التارجت: ${fmtVal(effectiveTiers[targetConfig.activeTier])} ${unitLabel}`
      ),
      '1_أولوية_الكوتشينج'
    );
    XLSX.utils.book_append_sheet(
      wb,
      styleSheet(
        buildRows(displayedRows),
        `متابعة تارجت وفجوات السيلز بالكامل | 1 نقطة = ${targetConfig.egpPerPoint} ج`
      ),
      '2_كل_السيلز_والفجوات'
    );
    XLSX.writeFile(wb, `Target_Pacing_Monitor_${periodTag}.xlsx`);
  };

  // Config draft helpers
  const patchConfig = (patch) => {
    onConfigDraftChange({ ...targetConfig, ...patch });
  };

  const handleModeSwitch = (nextMode) => {
    if (nextMode === targetConfig.mode) return;
    const rate = Number(targetConfig.egpPerPoint) || 250;
    const convert = (val) =>
      nextMode === 'egp' ? Math.round(val * rate) : Math.max(1, Math.round(val / rate));
    patchConfig({
      mode: nextMode,
      tiers: {
        A: convert(effectiveTiers.A),
        B: convert(effectiveTiers.B),
        C: convert(effectiveTiers.C)
      }
    });
  };

  const handleApplyMonthBenchmark = (m) => {
    const baseVal = targetConfig.mode === 'points' ? Math.round(m.avgPoints) : Math.round(m.avgRev);
    patchConfig({
      useAutoPeakDefault: false,
      tiers: {
        A: baseVal,
        B: Math.round(baseVal * 0.75),
        C: Math.round(baseVal * 0.5)
      }
    });
  };

  const openRepTargetEditor = (item, e) => {
    if (e && e.stopPropagation) e.stopPropagation();
    const existing = targetConfig.perAgentTargets?.[item.employeeId];
    setEditingRepId(item.employeeId);
    setRepCustomDraft({
      tier: existing?.tier || item.assignedTier || targetConfig.activeTier,
      value: existing?.value ? String(existing.value) : String(item.monthlyTarget),
      workingDays: existing?.workingDays ? String(existing.workingDays) : ''
    });
  };

  const saveRepCustomTarget = (empId) => {
    const nextMap = { ...(targetConfig.perAgentTargets || {}) };
    const numVal = Number(repCustomDraft.value);
    const numDays = Number(repCustomDraft.workingDays);
    if (numVal > 0 || ['A', 'B', 'C'].includes(repCustomDraft.tier)) {
      nextMap[empId] = {
        tier: repCustomDraft.tier,
        ...(numVal > 0 && repCustomDraft.tier === 'CUSTOM' ? { value: numVal } : {}),
        ...(numDays > 0 ? { workingDays: numDays } : {})
      };
    }
    const nextCfg = { ...targetConfig, perAgentTargets: nextMap };
    onConfigDraftChange(nextCfg);
    setEditingRepId(null);
  };

  const clearRepCustomTarget = (empId) => {
    const nextMap = { ...(targetConfig.perAgentTargets || {}) };
    delete nextMap[empId];
    onConfigDraftChange({ ...targetConfig, perAgentTargets: nextMap });
    setEditingRepId(null);
  };

  const getStatusMeta = (st) => {
    if (st === 'on_track') {
      return {
        label: isEn ? 'On Track' : 'على المسار',
        color: t.good,
        bg: t.goodSoft,
        icon: CheckCircle2
      };
    }
    if (st === 'follow_up') {
      return {
        label: isEn ? 'Follow-up' : 'يحتاج متابعة',
        color: t.amber,
        bg: t.amberSoft,
        icon: Clock
      };
    }
    return {
      label: isEn ? 'Coaching Priority' : 'أولوية كوتشينج',
      color: t.berry,
      bg: t.BerrySoft,
      icon: ShieldAlert
    };
  };

  return (
    <div className="space-y-5 animate-fade-up">
      {/* 0. Clear Honest Cycle Status Banner (Completed Past vs Live Current vs Empty Current) */}
      {isEmptyCurrent ? (
        <section
          className="p-8 rounded-3xl border text-center space-y-4 animate-fade-up"
          style={{
            backgroundColor: t.cardBg,
            borderColor: t.amber,
            boxShadow: t.shadow
          }}
        >
          <div
            className="w-14 h-14 rounded-2xl mx-auto flex items-center justify-center"
            style={{ backgroundColor: t.amberSoft, color: t.amber }}
          >
            <Calendar size={28} />
          </div>
          <div className="space-y-1.5 max-w-xl mx-auto">
            <h3 className="text-lg font-black" style={{ color: t.textPrimary }}>
              {isEn
                ? `No subscriptions uploaded yet for Current Cycle (${startDate} → ${endDate})`
                : `لم يتم رفع أي اشتراكات لدورة الشهر الحالي (${startDate} ➔ ${endDate}) حتى الآن`}
            </h3>
            <p className="text-xs md:text-sm font-semibold leading-relaxed" style={{ color: t.textSecondary }}>
              {isEn
                ? `Latest uploaded subscription date in database is ${latestUploadedDate || 'N/A'}. Once you upload this month's Subscriptions sheet, daily To-Date Pacing will activate automatically.`
                : `آخر تاريخ اشتراكات مرفوع في قاعدة البيانات حالياً هو (${latestUploadedDate || '-'}). بمجرد رفع شيت اشتراكات الشهر الحالي، هتشتغل حسبة "المفروض لحد اليوم" و"تحقيق اليوم %" تلقائياً.`}
            </p>
          </div>
          <div className="flex flex-wrap items-center justify-center gap-2.5 pt-1">
            {onOpenUploadModal && (
              <button
                type="button"
                onClick={onOpenUploadModal}
                className="px-5 py-2.5 rounded-2xl text-xs font-black cursor-pointer transition-all hover:opacity-90"
                style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
              >
                ⬆️ {isEn ? 'Upload Current Month Subscriptions' : 'رفع شيت اشتراكات الشهر الحالي'}
              </button>
            )}
            {latestWithDataMonth && (
              <button
                type="button"
                onClick={() => onSelectCycle(latestWithDataMonth.startDate, latestWithDataMonth.endDate)}
                className="px-5 py-2.5 rounded-2xl border text-xs font-black cursor-pointer transition-all hover:scale-[1.02]"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              >
                📁 {isEn ? `Review Last Uploaded Cycle (${latestWithDataMonth.shortLabel})` : `مراجعة آخر دورة مرفوعة (${latestWithDataMonth.shortLabel})`}
              </button>
            )}
          </div>
        </section>
      ) : (
      <>
      {isCompletedPast && (
        <div
          className="px-4 py-3 rounded-2xl border flex flex-wrap items-center justify-between gap-3 text-xs"
          style={{
            backgroundColor: t.amberSoft,
            borderColor: t.amber
          }}
        >
          <div className="flex flex-wrap items-center gap-2 font-extrabold" style={{ color: t.textPrimary }}>
            <span className="px-2 py-0.5 rounded-lg text-[10px] font-black" style={{ backgroundColor: t.amber, color: '#FDFBF7' }}>
              {isEn ? 'COMPLETED CYCLE' : 'دورة سابقة منتهية'}
            </span>
            <span>
              {isEn
                ? `Viewing historical cycle (${startDate} → ${endDate}). Latest uploaded data ends on ${latestUploadedDate || endDate}.`
                : `المعروض حالياً هو دورة سابقة منتهية (${startDate} ➔ ${endDate}) — آخر اشتراكات مرفوعة حتى ${latestUploadedDate || endDate}.`}
            </span>
            {!hasCurrentCycleData && currentCycle && (
              <span className="font-bold" style={{ color: t.textSecondary }}>
                {isEn
                  ? `(Current cycle ${currentCycle.shortLabel} has 0 uploaded subscriptions yet)`
                  : `(دورة الشهر الحالي ${currentCycle.shortLabel} لم تُرفع اشتراكاتها بعد)`}
              </span>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            {currentCycle && !hasCurrentCycleData && (
              <button
                type="button"
                onClick={() => onSelectCycle(currentCycle.startDate, currentCycle.endDate)}
                className="px-3 py-1 rounded-xl border text-[11px] font-extrabold cursor-pointer"
                style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textSecondary }}
              >
                📅 {isEn ? `Current Cycle (0)` : `الدورة الحالية (0 اشتراكات)`}
              </button>
            )}
            {onOpenUploadModal && !hasCurrentCycleData && (
              <button
                type="button"
                onClick={onOpenUploadModal}
                className="px-3 py-1 rounded-xl text-[11px] font-extrabold cursor-pointer"
                style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
              >
                ⬆️ {isEn ? 'Upload New Month' : 'رفع اشتراكات الشهر الحالي'}
              </button>
            )}
          </div>
        </div>
      )}

      {isLiveCurrent && (
        <div
          className="px-4 py-2.5 rounded-2xl border flex flex-wrap items-center justify-between gap-2 text-xs font-extrabold"
          style={{ backgroundColor: t.goodSoft, borderColor: t.good, color: t.good }}
        >
          <span className="inline-flex items-center gap-2">
            <span className="w-2 h-2 rounded-full animate-pulse-dot" style={{ backgroundColor: t.good }} />
            {isEn
              ? `LIVE CURRENT CYCLE (${startDate} → ${endDate}) • Subscriptions updated through ${pacing.referenceDate || latestUploadedDate}`
              : `🟢 دورة الشهر الحالي جارية (${startDate} ➔ ${endDate}) • آخر تحديث اشتراكات حتى ${pacing.referenceDate || latestUploadedDate}`}
          </span>
          <span className="tabular-nums">
            {isEn ? `Working Day ${elapsedWorkingDays} / ${totalWorkingDays}` : `يوم عمل ${elapsedWorkingDays} من ${totalWorkingDays}`}
          </span>
        </div>
      )}

      {/* 1. Smart All-Time Cycle Quick-Jump Dropdown */}
      {isAllTime && availableMonths.length > 0 && (
        <div
          className="px-4 py-3 rounded-2xl border flex flex-wrap items-center justify-between gap-3 text-xs"
          style={{
            background: darkMode
              ? 'linear-gradient(135deg, rgba(214,119,78,0.12), rgba(78,163,201,0.08))'
              : 'linear-gradient(135deg, rgba(184,90,52,0.08), rgba(31,107,140,0.06))',
            borderColor: t.accent
          }}
        >
          <div className="flex items-center gap-2 font-extrabold" style={{ color: t.textPrimary }}>
            <Calendar size={15} style={{ color: t.accent }} />
            <span>
              {isEn
                ? `Showing All-Time (${monthsCountInPeriod} cycles scaled). Pick a single month for exact pacing:`
                : `معروض حالياً كل الفترات (${monthsCountInPeriod} دورات مجمعة) — اختر دورة شهر محددة للمتابعة الدقيقة:`}
            </span>
          </div>
          <select
            value=""
            onChange={(e) => {
              const found = availableMonths.find((x) => x.ym === e.target.value);
              if (found) onSelectCycle(found.startDate, found.endDate);
            }}
            className="px-3 py-1.5 rounded-xl border text-xs font-extrabold cursor-pointer focus:outline-none"
            style={{ backgroundColor: t.cardBg, borderColor: t.accent, color: t.accent }}
          >
            <option value="">{isEn ? '📅 Jump to a monthly cycle...' : '📅 اختر دورة شهر محددة...'}</option>
            {availableMonths.map((m) => (
              <option key={m.ym} value={m.ym}>
                {m.shortLabel} ({(m.count || 0).toLocaleString()})
              </option>
            ))}
          </select>
        </div>
      )}

      {/* 1B. Transparent Formula & Roster Integrity Strip */}
      <div
        className="px-4 py-2.5 rounded-2xl border flex flex-wrap items-center justify-between gap-2 text-[11px] font-bold"
        style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textSecondary }}
      >
        <span>
          📐 <strong style={{ color: t.textPrimary }}>{isEn ? 'Calculation Basis:' : 'أساس الحسبة:'}</strong>{' '}
          {isEn
            ? `Expected = Target (${fmtVal(effectiveTiers[targetConfig.activeTier])}${monthsCountInPeriod > 1 ? ` × ${monthsCountInPeriod} mo` : ''}) × (${elapsedWorkingDays}/${totalWorkingDays} days) • Student CR% • Weighted AOV: ${teamBenchmarks.avgAOV} EGP • Bundles: ${teamBenchmarks.avgBundlePct}%`
            : `المتوقع = التارجت (${fmtVal(effectiveTiers[targetConfig.activeTier])}${monthsCountInPeriod > 1 ? ` × ${monthsCountInPeriod} شهور` : ''}) × (${elapsedWorkingDays} ÷ ${totalWorkingDays} يوم) • CR% طلاب • متوسط AOV مرجّح: ${teamBenchmarks.avgAOV} ج • باقات: ${teamBenchmarks.avgBundlePct}%`}
        </span>

        {hasDirectory && onToggleActiveSalesOnly && (
          <div className="flex flex-wrap items-center gap-2">
            {activeSalesOnly && excludedCounts && excludedCounts.totalExcluded > 0 && (
              <span
                className="px-2.5 py-0.5 rounded-lg text-[10px] font-extrabold"
                style={{ backgroundColor: t.goodSoft, color: t.good }}
              >
                {isEn
                  ? `✅ Active Sales Only (${summary.totalReps}) • Excluded ${excludedCounts.inactiveCount} Inactive + ${excludedCounts.nonSalesCount} Coord/Data/Admin`
                  : `✅ سيلز نشطين فقط (${summary.totalReps}) • مستبعد ${excludedCounts.inactiveCount} غير نشط + ${excludedCounts.nonSalesCount} كوردينيتور/داتا/أدمن`}
              </span>
            )}
            <select
              value={activeSalesOnly ? 'active_sales' : 'all'}
              onChange={(e) => onToggleActiveSalesOnly(e.target.value === 'active_sales')}
              className="px-2.5 py-1 rounded-xl border text-[11px] font-extrabold cursor-pointer focus:outline-none"
              style={{
                backgroundColor: activeSalesOnly ? t.cardBg : t.amberSoft,
                borderColor: activeSalesOnly ? t.cardBorder : t.amber,
                color: activeSalesOnly ? t.textPrimary : t.amber
              }}
            >
              <option value="active_sales">
                {isEn ? `✅ Active Sales Only (${summary.totalReps})` : `✅ سيلز نشطين فقط (${summary.totalReps})`}
              </option>
              <option value="all">
                {isEn ? '🌐 Show All Roster (Incl. Inactive/Coord)' : '🌐 الكل (بالمتوقفين والكوردينيتورز)'}
              </option>
            </select>
          </div>
        )}
      </div>

      {/* 2. Executive Hero Command Deck (3 Visually Rich Cards) */}
      <section className="grid grid-cols-1 xl:grid-cols-12 gap-4">
        {/* Card A: Animated Radial Pacing Gauge + 3-Stage Milestone Meter (C -> B -> A) */}
        <div
          className="xl:col-span-4 p-5 rounded-3xl border card-lift flex flex-col justify-between relative overflow-hidden"
          style={{
            backgroundColor: t.cardBg,
            borderColor: t.cardBorder,
            boxShadow: t.shadow
          }}
        >
          {/* Ambient radial highlight */}
          <div
            className="pointer-events-none absolute -top-12 -left-12 w-40 h-40 rounded-full opacity-20 blur-2xl"
            style={{ backgroundColor: gaugeColor }}
          />

          <div className="flex items-center justify-between gap-2 relative">
            <div>
              <span className="text-xs font-extrabold flex items-center gap-1.5" style={{ color: t.textSecondary }}>
                <Target size={15} style={{ color: t.accent }} />
                <span>
                  {isLiveCurrent
                    ? isEn ? 'Live To-Date Target Pacing' : 'مؤشر تحقيق المسار اليومي (مباشر)'
                    : isSimulatedPace
                    ? isEn ? `Simulated Pacing (Day ${elapsedWorkingDays})` : `محاكاة المسار (يوم عمل ${elapsedWorkingDays})`
                    : isEn ? 'Cycle Target Attainment' : 'مؤشر تحقيق تارجت الدورة'}
                </span>
              </span>
              <p className="text-[11px] font-semibold mt-0.5" style={{ color: t.textMuted }}>
                {isEn
                  ? `Stage ${targetConfig.activeTier} • ${elapsedWorkingDays}/${totalWorkingDays} working days`
                  : `المستوى ${targetConfig.activeTier} • ${isCompletedPast && !isSimulatedPace ? `دورة مكتملة (${totalWorkingDays}/${totalWorkingDays} يوم)` : `يوم عمل ${elapsedWorkingDays} من ${totalWorkingDays}`}`}
              </p>
            </div>
            <span
              className="px-2.5 py-1 rounded-xl text-[11px] font-black tabular-nums"
              style={{ backgroundColor: t.accentSoft, color: t.accent }}
            >
              1 pt = {targetConfig.egpPerPoint} {cur}
            </span>
          </div>

          {/* Radial SVG Ring + Stats */}
          <div className="flex items-center justify-between gap-4 my-3 relative">
            <div className="relative w-[134px] h-[134px] shrink-0 flex items-center justify-center">
              <svg viewBox="0 0 136 136" className="w-full h-full -rotate-90">
                <defs>
                  <linearGradient id="pacingRingGrad" x1="0%" y1="0%" x2="100%" y2="100%">
                    <stop offset="0%" stopColor={gaugeColor} />
                    <stop offset="100%" stopColor={t.accent} />
                  </linearGradient>
                </defs>
                <circle
                  cx="68"
                  cy="68"
                  r={gaugeRadius}
                  fill="none"
                  stroke={t.inputBg}
                  strokeWidth="11"
                />
                <circle
                  cx="68"
                  cy="68"
                  r={gaugeRadius}
                  fill="none"
                  stroke="url(#pacingRingGrad)"
                  strokeWidth="11"
                  strokeLinecap="round"
                  strokeDasharray={gaugeCircumference}
                  strokeDashoffset={gaugeOffset}
                  className="ring-progress"
                  style={{ filter: `drop-shadow(0 0 6px ${gaugeColor}55)` }}
                />
              </svg>
              <div className="absolute inset-0 flex flex-col items-center justify-center text-center">
                <span className="text-2xl font-black tabular-nums leading-none" style={{ color: gaugeColor }}>
                  {activeOverallPacingPct}%
                </span>
                <span className="text-[10px] font-bold mt-1" style={{ color: t.textMuted }}>
                  {gaugeSubLabel}
                </span>
              </div>
            </div>

            <div className="flex-1 min-w-0 space-y-2 text-xs">
              <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
                <span className="text-[10px] font-bold block" style={{ color: t.textMuted }}>
                  {isEn ? 'Team Avg Actual' : 'متوسط السيلز الفعلي'}
                </span>
                <span className="text-base font-black tabular-nums" style={{ color: t.textPrimary }}>
                  {fmtVal(teamBenchmarks.teamAvgValue)} <span className="text-[10px] font-bold">{unitLabel}</span>
                </span>
              </div>
              <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
                <span className="text-[10px] font-bold block" style={{ color: t.textMuted }}>
                  {expectedLabelShort}
                </span>
                <span className="text-base font-black tabular-nums" style={{ color: t.accent }}>
                  {fmtVal(refExpectedLine)} <span className="text-[10px] font-bold">{unitLabel}</span>
                </span>
              </div>
            </div>
          </div>

          {/* 3-Stage Milestone Selector Dropdown (A / B / C) */}
          <div className="pt-3 border-t space-y-1.5" style={{ borderColor: t.cardBorder }}>
            <div className="flex items-center justify-between text-[10px] font-extrabold" style={{ color: t.textMuted }}>
              <span>{isEn ? 'Active Target Stage (A / B / C)' : 'مرحلة التارجت الفعّالة (A / B / C)'}</span>
              {targetConfig.useAutoPeakDefault && peakMonth && (
                <span style={{ color: t.good }}>
                  ✨ {isEn ? `Auto Peak (${peakMonth.shortLabelAr})` : `افتراضي أعلى متوسط (${peakMonth.shortLabelAr})`}
                </span>
              )}
            </div>
            <select
              value={targetConfig.activeTier}
              onChange={(e) => patchConfig({ activeTier: e.target.value })}
              className="w-full px-3 py-2 rounded-xl border text-xs font-black cursor-pointer focus:outline-none"
              style={{ backgroundColor: t.inputBg, borderColor: t.accent, color: t.textPrimary }}
            >
              <option value="A">
                {isEn
                  ? `🥇 Stage A (Full Target) — ${fmtVal(effectiveTiers.A)} ${unitLabel}`
                  : `🥇 مرحلة A (التارجت الكامل) — ${fmtVal(effectiveTiers.A)} ${unitLabel}`}
              </option>
              <option value="B">
                {isEn
                  ? `🥈 Stage B (Mid Target) — ${fmtVal(effectiveTiers.B)} ${unitLabel}`
                  : `🥈 مرحلة B (المستوى المتوسط) — ${fmtVal(effectiveTiers.B)} ${unitLabel}`}
              </option>
              <option value="C">
                {isEn
                  ? `🥉 Stage C (Base Target) — ${fmtVal(effectiveTiers.C)} ${unitLabel}`
                  : `🥉 مرحلة C (المستوى الأساسي) — ${fmtVal(effectiveTiers.C)} ${unitLabel}`}
              </option>
            </select>
          </div>
        </div>

        {/* Card B: Interactive Status Distribution & 1-Click Filter Cards */}
        <div
          className="xl:col-span-4 p-5 rounded-3xl border card-lift flex flex-col justify-between"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
        >
          <div className="flex items-center justify-between gap-2">
            <div>
              <span className="text-xs font-extrabold" style={{ color: t.textSecondary }}>
                {isEn ? 'Sales Team Pacing Breakdown' : 'توزيع حالة التارجت (اضغط للفلترة)'}
              </span>
              <p className="text-[11px] font-semibold mt-0.5" style={{ color: t.textMuted }}>
                {isEn
                  ? `${visibleCounts.total} evaluated reps • Click any tier to filter`
                  : `${visibleCounts.total} موظف سيلز تحت التقييم • اضغط على أي حالة للفلترة`}
              </p>
            </div>
            {statusFilter !== 'all' && (
              <button
                type="button"
                onClick={() => setStatusFilter('all')}
                className="px-2 py-1 rounded-lg text-[10px] font-extrabold cursor-pointer"
                style={{ backgroundColor: t.inputBg, color: t.accent }}
              >
                {isEn ? 'Show All' : 'إظهار الكل'}
              </button>
            )}
          </div>

          {/* Animated Segmented Distribution Bar */}
          <div className="my-3 space-y-2">
            <div className="w-full h-3.5 rounded-full overflow-hidden flex gap-0.5 p-0.5" style={{ backgroundColor: t.inputBg }}>
              <div
                className="h-full rounded-full pacing-bar-fill"
                style={{ width: `${visibleCounts.onTrackPct}%`, backgroundColor: t.good }}
              />
              <div
                className="h-full rounded-full pacing-bar-fill"
                style={{ width: `${visibleCounts.followUpPct}%`, backgroundColor: t.amber }}
              />
              <div
                className="h-full rounded-full pacing-bar-fill"
                style={{ width: `${visibleCounts.coachingPct}%`, backgroundColor: t.berry }}
              />
            </div>

            <div className="grid grid-cols-3 gap-2 pt-1">
              {[
                {
                  id: 'on_track',
                  label: isEn ? 'On Track' : 'على المسار',
                  rule: `≥ ${targetConfig.onTrackThreshold}%`,
                  count: visibleCounts.onTrack,
                  pct: visibleCounts.onTrackPct,
                  color: t.good,
                  soft: t.goodSoft
                },
                {
                  id: 'follow_up',
                  label: isEn ? 'Follow-up' : 'متابعة',
                  rule: `${targetConfig.followUpThreshold}–${targetConfig.onTrackThreshold - 1}%`,
                  count: visibleCounts.followUp,
                  pct: visibleCounts.followUpPct,
                  color: t.amber,
                  soft: t.amberSoft
                },
                {
                  id: 'coaching',
                  label: isEn ? 'Coaching' : 'أولوية كوتشينج',
                  rule: `< ${targetConfig.followUpThreshold}%`,
                  count: visibleCounts.coaching,
                  pct: visibleCounts.coachingPct,
                  color: t.berry,
                  soft: t.BerrySoft
                }
              ].map((st) => {
                const active = statusFilter === st.id;
                return (
                  <button
                    key={st.id}
                    type="button"
                    onClick={() => setStatusFilter((prev) => (prev === st.id ? 'all' : st.id))}
                    className="p-2.5 rounded-2xl border text-center cursor-pointer transition-all hover:scale-[1.03]"
                    style={{
                      backgroundColor: active ? st.soft : t.altRowBg,
                      borderColor: active ? st.color : t.cardBorder,
                      boxShadow: active ? `0 0 0 1px ${st.color}` : 'none'
                    }}
                  >
                    <div className="text-[10px] font-black truncate" style={{ color: st.color }}>
                      {st.label}
                    </div>
                    <div className="text-xl font-black tabular-nums leading-tight mt-1" style={{ color: t.textPrimary }}>
                      {st.count}
                    </div>
                    <div className="text-[10px] font-bold tabular-nums mt-0.5" style={{ color: t.textMuted }}>
                      {st.pct}% • {st.rule}
                    </div>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Active Team Benchmarks Bar (Used for Root-Cause Diagnostics) */}
          <div
            className="pt-3 border-t grid grid-cols-3 gap-2 text-center"
            style={{ borderColor: t.cardBorder }}
            {...tipProps(
              isEn ? 'Active Sales Team Averages' : 'متوسطات فريق السيلز (مرجع كشف الأسباب)',
              isEn
                ? 'Each rep is compared against these live team averages to pinpoint exact root causes (Leads, CR%, AOV/Bundles).'
                : 'السيستم بيقارن كل موظف بالمتوسطات الفعلية دي عشان يكشفلك فوراً سبب التأخير (نقص داتا ولا تحويل ولا Up-Sell).',
              ''
            )}
          >
            <div className="p-1.5 rounded-xl" style={{ backgroundColor: t.inputBg }}>
              <div className="text-[9px] font-bold" style={{ color: t.textMuted }}>{isEn ? 'Avg Leads' : 'متوسط الليدز'}</div>
              <div className="text-xs font-black tabular-nums" style={{ color: t.textPrimary }}>{teamBenchmarks.avgLeads.toLocaleString()}</div>
            </div>
            <div className="p-1.5 rounded-xl" style={{ backgroundColor: t.inputBg }}>
              <div className="text-[9px] font-bold" style={{ color: t.textMuted }}>{isEn ? 'Avg CR%' : 'متوسط CR%'}</div>
              <div className="text-xs font-black tabular-nums" style={{ color: t.teal }}>{teamBenchmarks.avgCR}%</div>
            </div>
            <div className="p-1.5 rounded-xl" style={{ backgroundColor: t.inputBg }}>
              <div className="text-[9px] font-bold" style={{ color: t.textMuted }}>{isEn ? 'Avg AOV / Bdl' : 'متوسط AOV'}</div>
              <div className="text-xs font-black tabular-nums" style={{ color: t.good }}>
                {teamBenchmarks.avgAOV} {cur}
              </div>
            </div>
          </div>
        </div>

        {/* Card C: Live Working Days Slider + Monthly Benchmarks + Export/Copy */}
        <div
          className="xl:col-span-4 p-5 rounded-3xl border card-lift flex flex-col justify-between gap-3"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
        >
          {/* Working Days Live Pacing Slider (5 days/week) */}
          <div className="space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-extrabold flex items-center gap-1.5" style={{ color: t.textSecondary }}>
                <Flame size={14} style={{ color: t.amber }} />
                <span>{isEn ? 'Working Days Pacing Simulator' : 'مؤشر أيام الشغل الفعلية (5 أيام/أسبوع)'}</span>
              </span>
              <div className="flex items-center gap-1.5">
                <span
                  className="px-2 py-0.5 rounded-lg text-[11px] font-black tabular-nums"
                  style={{ backgroundColor: t.amberSoft, color: t.amber }}
                >
                  {elapsedWorkingDays} / {totalWorkingDays} ({paceRatioPct}%)
                </span>
                {targetConfig.elapsedWorkingDays !== null && (
                  <button
                    type="button"
                    onClick={() => patchConfig({ elapsedWorkingDays: null })}
                    className="p-1 rounded-lg border cursor-pointer"
                    style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textMuted }}
                    title={isEn ? 'Reset to automatic day count' : 'رجوع للحساب التلقائي'}
                  >
                    <RotateCcw size={11} />
                  </button>
                )}
              </div>
            </div>
            <input
              type="range"
              min={1}
              max={totalWorkingDays}
              step={1}
              value={Math.round(elapsedWorkingDays)}
              onChange={(e) => patchConfig({ elapsedWorkingDays: Number(e.target.value) })}
              className="w-full pacing-slider cursor-pointer"
              style={{
                background: `linear-gradient(${isEn ? 'to right' : 'to left'}, ${t.accent} ${paceRatioPct}%, ${t.inputBg} ${paceRatioPct}%)`
              }}
            />
            <div className="flex items-center justify-between text-[10px] font-semibold" style={{ color: t.textMuted }}>
              <span>{isEn ? 'Day 1' : 'يوم 1'}</span>
              <span>{isEn ? '2 weekly days off excluded' : 'بعد خصم يومين الإجازة الأسبوعية'}</span>
              <span>{isEn ? `Day ${totalWorkingDays}` : `يوم ${totalWorkingDays}`}</span>
            </div>
          </div>

          {/* Monthly Avg Points Benchmark Dropdown */}
          {benchmarks?.months?.length > 0 && (
            <div className="space-y-1.5 pt-2 border-t" style={{ borderColor: t.cardBorder }}>
              <label className="text-[10px] font-extrabold block" style={{ color: t.textMuted }}>
                {isEn ? 'Apply Monthly Avg as Target Benchmark' : 'تطبيق متوسط نقاط أي شهر كتارجت مرجعي'}
              </label>
              <select
                value=""
                onChange={(e) => {
                  const found = benchmarks.months.find((x) => x.ym === e.target.value);
                  if (found) handleApplyMonthBenchmark(found);
                }}
                className="w-full px-3 py-1.5 rounded-xl border text-xs font-extrabold cursor-pointer focus:outline-none"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              >
                <option value="">
                  {isEn
                    ? `📊 Select month benchmark (Peak: ${peakMonth ? Math.round(peakMonth.avgPoints) : '-'} pts)...`
                    : `📊 اختر متوسط شهر لتطبيقه (الأعلى: ${peakMonth ? `${peakMonth.shortLabelAr} • ${Math.round(peakMonth.avgPoints)} نقطة` : '-'})...`}
                </option>
                {benchmarks.months.map((m) => {
                  const isPeak = peakMonth && peakMonth.ym === m.ym;
                  const valDisp =
                    targetConfig.mode === 'points'
                      ? `${Math.round(m.avgPoints)} ${isEn ? 'pts' : 'نقطة'}`
                      : `${Math.round(m.avgRev).toLocaleString()} ${cur}`;
                  return (
                    <option key={m.ym} value={m.ym}>
                      {isPeak ? '★ ' : ''}
                      {isEn ? m.shortLabel : `${m.shortLabelAr} (${m.startDate.slice(5)} ➔ ${m.endDate.slice(5)})`} — {valDisp} ({m.activeReps} {isEn ? 'reps' : 'سيلز'})
                    </option>
                  );
                })}
              </select>
            </div>
          )}

          {/* Action Buttons Row */}
          <div className="grid grid-cols-3 gap-2 pt-2 border-t" style={{ borderColor: t.cardBorder }}>
            <button
              type="button"
              onClick={() => setShowSettings((v) => !v)}
              className="py-2 px-2.5 rounded-xl border text-[11px] font-extrabold flex items-center justify-center gap-1.5 cursor-pointer transition-all"
              style={{
                backgroundColor: showSettings ? t.accent : t.accentSoft,
                borderColor: t.accent,
                color: showSettings ? '#FDFBF7' : t.accent
              }}
            >
              <Sliders size={13} />
              <span>{isEn ? 'Settings' : 'الإعدادات'}</span>
            </button>

            <button
              type="button"
              onClick={handleCopyDailyReport}
              className="py-2 px-2.5 rounded-xl border text-[11px] font-extrabold flex items-center justify-center gap-1.5 cursor-pointer transition-all"
              style={{
                backgroundColor: copiedReport ? t.good : t.inputBg,
                borderColor: copiedReport ? t.good : t.cardBorder,
                color: copiedReport ? '#FDFBF7' : t.textPrimary
              }}
            >
              {copiedReport ? <Check size={13} /> : <Copy size={13} />}
              <span>{copiedReport ? (isEn ? 'Copied!' : 'تم النسخ') : isEn ? 'Copy Report' : 'نسخ التقرير'}</span>
            </button>

            <button
              type="button"
              onClick={handleExportPacingExcel}
              className="py-2 px-2.5 rounded-xl text-[11px] font-extrabold flex items-center justify-center gap-1.5 cursor-pointer transition-opacity hover:opacity-90"
              style={{ backgroundColor: t.good, color: '#FDFBF7' }}
            >
              <Download size={13} />
              <span>{isEn ? 'Excel' : 'شيت Excel'}</span>
            </button>
          </div>
        </div>
      </section>

      {/* 3. Slide-Down Target & Points Settings Studio */}
      {showSettings && (
        <section
          className="p-5 rounded-3xl border animate-fade-up space-y-4"
          style={{
            backgroundColor: t.cardBg,
            borderColor: t.accent,
            boxShadow: t.shadow
          }}
        >
          <div className="flex flex-wrap items-center justify-between gap-2 pb-3 border-b" style={{ borderColor: t.cardBorder }}>
            <div className="flex items-center gap-2">
              <div className="p-2 rounded-xl" style={{ backgroundColor: t.accentSoft, color: t.accent }}>
                <Sliders size={16} />
              </div>
              <div>
                <h3 className="text-sm font-black" style={{ color: t.textPrimary }}>
                  {isEn ? 'Target Stages (A / B / C) & Points Conversion Studio' : 'إعدادات التارجت المتغير (A / B / C) ومعامل النقطة'}
                </h3>
                <p className="text-[11px] font-semibold" style={{ color: t.textMuted }}>
                  {isEn
                    ? 'Adjust monthly targets, EGP per point, working days, and status thresholds — sync directly to Supabase.'
                    : 'عدّل قيمة النقطة والتارجت الشهري والمراحل الثلاثة في أي وقت واحفظهم على Supabase ليظهروا لكل الفريق.'}
                </p>
              </div>
            </div>

            <div className="flex items-center gap-2">
              {peakMonth && (
                <button
                  type="button"
                  onClick={() =>
                    patchConfig({
                      useAutoPeakDefault: true,
                      tiers: {
                        A: targetConfig.mode === 'points' ? Math.round(peakMonth.avgPoints) : Math.round(peakMonth.avgRev),
                        B: Math.round((targetConfig.mode === 'points' ? peakMonth.avgPoints : peakMonth.avgRev) * 0.75),
                        C: Math.round((targetConfig.mode === 'points' ? peakMonth.avgPoints : peakMonth.avgRev) * 0.5)
                      }
                    })
                  }
                  className="px-3 py-1.5 rounded-xl border text-[11px] font-extrabold cursor-pointer flex items-center gap-1"
                  style={{ backgroundColor: t.goodSoft, borderColor: t.good, color: t.good }}
                >
                  <Sparkles size={12} />
                  <span>{isEn ? `Auto Peak (${Math.round(peakMonth.avgPoints)} pts)` : `تلقائي أعلى شهر (${Math.round(peakMonth.avgPoints)} نقطة)`}</span>
                </button>
              )}
              <button
                type="button"
                onClick={() => setShowSettings(false)}
                className="p-1.5 rounded-xl border cursor-pointer"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textMuted }}
              >
                <X size={15} />
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3.5 text-xs">
            {/* EGP per Point */}
            <div className="space-y-1">
              <label className="font-extrabold block" style={{ color: t.textSecondary }}>
                {isEn ? 'EGP per 1 Point (Monthly Variable)' : 'قيمة النقطة الواحدة بالجنيه (متغير شهرياً)'}
              </label>
              <input
                type="number"
                min={1}
                step={10}
                value={targetConfig.egpPerPoint}
                onChange={(e) => patchConfig({ egpPerPoint: Math.max(1, Number(e.target.value) || 250) })}
                className="w-full px-3 py-2 rounded-xl border font-black tabular-nums focus:outline-none"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              />
            </div>

            {/* Target Mode Dropdown */}
            <div className="space-y-1">
              <label className="font-extrabold block" style={{ color: t.textSecondary }}>
                {isEn ? 'Target Unit Mode' : 'وحدة قياس التارجت'}
              </label>
              <select
                value={targetConfig.mode}
                onChange={(e) => handleModeSwitch(e.target.value)}
                className="w-full px-3 py-2 rounded-xl border font-black cursor-pointer focus:outline-none"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              >
                <option value="points">⭐ {isEn ? 'Points (pts)' : 'بالنقاط (Points)'}</option>
                <option value="egp">💰 {isEn ? 'Revenue (EGP)' : 'بالفلوس (جنيه EGP)'}</option>
              </select>
            </div>

            {/* Working Days per Cycle */}
            <div className="space-y-1">
              <label className="font-extrabold block" style={{ color: t.textSecondary }}>
                {isEn ? 'Working Days / Month (Excl. 2 off/wk)' : 'أيام العمل الفعلية في الشهر (بعد الإجازات)'}
              </label>
              <input
                type="number"
                min={1}
                max={31}
                value={targetConfig.workingDaysPerCycle}
                onChange={(e) =>
                  patchConfig({ workingDaysPerCycle: Math.min(31, Math.max(1, Number(e.target.value) || 22)) })
                }
                className="w-full px-3 py-2 rounded-xl border font-black tabular-nums focus:outline-none"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              />
            </div>

            {/* Status Thresholds */}
            <div className="space-y-1">
              <label className="font-extrabold block" style={{ color: t.textSecondary }}>
                {isEn ? 'On Track % / Coaching Priority %' : 'عتبة على المسار % / أولوية الكوتشينج %'}
              </label>
              <div className="grid grid-cols-2 gap-1.5">
                <input
                  type="number"
                  min={50}
                  max={120}
                  value={targetConfig.onTrackThreshold}
                  onChange={(e) => patchConfig({ onTrackThreshold: Number(e.target.value) || 90 })}
                  className="w-full px-2.5 py-2 rounded-xl border font-black tabular-nums text-center focus:outline-none"
                  style={{ backgroundColor: t.goodSoft, borderColor: t.good, color: t.good }}
                  title={isEn ? 'On Track minimum %' : 'الحد الأدنى لـ على المسار %'}
                />
                <input
                  type="number"
                  min={20}
                  max={95}
                  value={targetConfig.followUpThreshold}
                  onChange={(e) => patchConfig({ followUpThreshold: Number(e.target.value) || 75 })}
                  className="w-full px-2.5 py-2 rounded-xl border font-black tabular-nums text-center focus:outline-none"
                  style={{ backgroundColor: t.BerrySoft, borderColor: t.berry, color: t.berry }}
                  title={isEn ? 'Below this % = Coaching Priority' : 'أقل من النسبة دي = أولوية كوتشينج'}
                />
              </div>
            </div>

            {/* Tier A, B, C inputs */}
            {[
              { key: 'A', labelAr: `مرحلة A — التارجت الكامل (${unitLabel})`, labelEn: `Stage A — Full Target (${unitLabel})`, color: t.good },
              { key: 'B', labelAr: `مرحلة B — المستوى المتوسط (${unitLabel})`, labelEn: `Stage B — Mid Target (${unitLabel})`, color: t.accent },
              { key: 'C', labelAr: `مرحلة C — المستوى الأساسي (${unitLabel})`, labelEn: `Stage C — Base Target (${unitLabel})`, color: t.teal }
            ].map((tier) => (
              <div key={tier.key} className="space-y-1">
                <label className="font-extrabold block" style={{ color: tier.color }}>
                  {isEn ? tier.labelEn : tier.labelAr}
                </label>
                <input
                  type="number"
                  min={1}
                  value={effectiveTiers[tier.key]}
                  onChange={(e) => {
                    const val = Math.max(1, Number(e.target.value) || 1);
                    patchConfig({
                      useAutoPeakDefault: false,
                      tiers: { ...effectiveTiers, [tier.key]: val }
                    });
                  }}
                  className="w-full px-3 py-2 rounded-xl border font-black tabular-nums focus:outline-none"
                  style={{ backgroundColor: t.inputBg, borderColor: tier.color, color: t.textPrimary }}
                />
              </div>
            ))}

            {/* Save to Cloud Button */}
            <div className="flex flex-col justify-end gap-1">
              <button
                type="button"
                disabled={savingConfig}
                onClick={() => onSaveConfigToCloud({ ...targetConfig, tiers: effectiveTiers })}
                className="w-full py-2.5 px-4 rounded-xl text-xs font-black flex items-center justify-center gap-2 cursor-pointer transition-all hover:opacity-95 disabled:opacity-60"
                style={{ backgroundColor: t.good, color: '#FDFBF7' }}
              >
                <Save size={14} />
                <span>
                  {savingConfig
                    ? isEn ? 'Saving to Cloud...' : 'جاري الحفظ...'
                    : isEn ? 'Save Settings to Supabase' : 'حفظ الإعدادات على Supabase'}
                </span>
              </button>
              {configSaveMsg && (
                <span className="text-[10px] font-extrabold text-center" style={{ color: t.good }}>
                  {configSaveMsg}
                </span>
              )}
            </div>
          </div>
        </section>
      )}

      {/* 4. Interactive Visual Pacing Bar Chart with Expected To-Date Reference Line */}
      {showVisualChart && chartData.length > 0 && (
        <section
          className="p-5 rounded-3xl border animate-fade-up"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
        >
          <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
            <div>
              <h3 className="text-sm md:text-base font-black flex items-center gap-2" style={{ color: t.textPrimary }}>
                <BarChart3 size={17} style={{ color: t.accent }} />
                <span>
                  {chartFocus === 'lagging'
                    ? isEn
                      ? `Pacing Gap Visual — Most Behind Pace vs Expected To-Date (${fmtVal(refExpectedLine)} ${unitLabel})`
                      : `مخطط فجوات التارجت — الأكثر تأخيراً مقابل المتوقع حتى اليوم (${fmtVal(refExpectedLine)} ${unitLabel})`
                    : isEn
                    ? `Top Pacing Leaders vs Expected To-Date (${fmtVal(refExpectedLine)} ${unitLabel})`
                    : `الأعلى تحقيقاً للمسار مقابل المتوقع حتى اليوم (${fmtVal(refExpectedLine)} ${unitLabel})`}
                </span>
              </h3>
              <p className="text-[11px] font-semibold mt-0.5" style={{ color: t.textMuted }}>
                {isEn
                  ? 'Dashed line marks the Expected To-Date benchmark. Bars colored by live pacing status.'
                  : 'الخط المتقطع يمثل المفروض تحقيقه لحد اليوم — الألوان تتغير تلقائياً حسب حالة المسار.'}
              </p>
            </div>

            <div className="flex items-center gap-2">
              <select
                value={chartFocus}
                onChange={(e) => setChartFocus(e.target.value)}
                className="px-3 py-1.5 rounded-xl border text-xs font-extrabold cursor-pointer focus:outline-none"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              >
                <option value="lagging">🔴 {isEn ? 'Most Behind Pace (15)' : 'الأكثر تأخيراً عن المسار (15)'}</option>
                <option value="leading">🟢 {isEn ? 'Top Pacing Leaders (15)' : 'الأعلى تحقيقاً للمسار (15)'}</option>
              </select>
              <button
                type="button"
                onClick={() => setShowVisualChart(false)}
                className="p-1.5 rounded-xl border cursor-pointer"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textMuted }}
                title={isEn ? 'Hide chart' : 'إخفاء الرسم البياني'}
              >
                <X size={14} />
              </button>
            </div>
          </div>

          <div className="h-64 w-full" dir="ltr">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={chartData} margin={{ top: 12, right: 20, left: 12, bottom: 20 }}>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke={t.gridline} />
                <XAxis dataKey="name" stroke={t.textMuted} fontSize={11} angle={-18} textAnchor="end" height={52} />
                <YAxis stroke={t.textMuted} fontSize={11} />
                <Tooltip
                  formatter={(value, _name, props) => [
                    `${fmtVal(value)} ${unitLabel} (Pacing: ${props.payload.pacingPct}%)`,
                    props.payload.fullName
                  ]}
                  contentStyle={{
                    backgroundColor: t.cardBg,
                    borderColor: t.accent,
                    borderRadius: '14px',
                    color: t.textPrimary,
                    boxShadow: t.shadow
                  }}
                />
                <ReferenceLine
                  y={refExpectedLine}
                  stroke={t.accent}
                  strokeDasharray="6 4"
                  strokeWidth={2}
                  label={{
                    value: `${isEn ? 'Expected' : 'المتوقع'}: ${fmtVal(refExpectedLine)}`,
                    position: 'insideTopRight',
                    fill: t.accent,
                    fontSize: 11,
                    fontWeight: 800
                  }}
                />
                <Bar dataKey="actual" radius={[8, 8, 0, 0]} maxBarSize={38}>
                  {chartData.map((entry, idx) => (
                    <Cell
                      key={idx}
                      fill={
                        entry.status === 'on_track'
                          ? t.good
                          : entry.status === 'follow_up'
                          ? t.amber
                          : t.berry
                      }
                    />
                  ))}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
        </section>
      )}

      {/* 5. Executive Target Pacing & Root-Cause Diagnostics Table */}
      <section
        className="rounded-3xl border overflow-hidden"
        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
      >
        {/* Table Toolbar */}
        <div className="p-4 md:px-5 border-b flex flex-wrap items-center justify-between gap-3" style={{ borderColor: t.cardBorder }}>
          <div className="flex flex-wrap items-center gap-2">
            <h3 className="text-base font-black" style={{ color: t.textPrimary }}>
              {isEn
                ? `Target Pacing & Gap Diagnostics (${displayedRows.length})`
                : `جدول متابعة التارجت وتحليل أسباب التأخير (${displayedRows.length})`}
            </h3>

            {/* Status Filter Dropdown */}
            <select
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value)}
              className="px-3 py-1.5 rounded-xl border text-xs font-extrabold cursor-pointer focus:outline-none"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
            >
              <option value="all">{isEn ? `All Statuses (${visibleCounts.total})` : `كل الحالات (${visibleCounts.total})`}</option>
              <option value="coaching">{isEn ? `🔴 Coaching Priority (${visibleCounts.coaching})` : `🔴 أولوية كوتشينج (${visibleCounts.coaching})`}</option>
              <option value="follow_up">{isEn ? `🟡 Needs Follow-up (${visibleCounts.followUp})` : `🟡 يحتاج متابعة (${visibleCounts.followUp})`}</option>
              <option value="on_track">{isEn ? `🟢 On Track (${visibleCounts.onTrack})` : `🟢 على المسار (${visibleCounts.onTrack})`}</option>
            </select>

            {/* Independent Sort Control */}
            <select
              value={sortBy}
              onChange={(e) => setSortBy(e.target.value)}
              className="px-3 py-1.5 rounded-xl border text-xs font-extrabold cursor-pointer focus:outline-none"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
            >
              <option value="pacing_asc">📉 {isEn ? 'Sort: Lowest Pacing First' : 'ترتيب: الأكثر تأخيراً أولاً (Pacing ↑)'}</option>
              <option value="gap_desc">🔥 {isEn ? 'Sort: Largest Gap First' : 'ترتيب: أكبر فجوة أولاً (Gap ↓)'}</option>
              <option value="pacing_desc">🚀 {isEn ? 'Sort: Highest Pacing First' : 'ترتيب: الأعلى تحقيقاً أولاً (Pacing ↓)'}</option>
              <option value="vs_avg_desc">📊 {isEn ? 'Sort: vs Team Average' : 'ترتيب: الأعلى مقارنة بالمتوسط'}</option>
              <option value="attainment_desc">🎯 {isEn ? 'Sort: Full Target %' : 'ترتيب: نسبة التارجت الشهري %'}</option>
            </select>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <label className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-[11px] font-extrabold cursor-pointer select-none"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textSecondary }}
            >
              <input
                type="checkbox"
                checked={hideZeroSales}
                onChange={(e) => setHideZeroSales(e.target.checked)}
                className="accent-amber-700 cursor-pointer"
              />
              <span>{isEn ? 'Active reps only (>0)' : 'النشطين فقط (أكبر من 0)'}</span>
            </label>

            {!showVisualChart && (
              <button
                type="button"
                onClick={() => setShowVisualChart(true)}
                className="px-3 py-1.5 rounded-xl border text-xs font-extrabold flex items-center gap-1 cursor-pointer"
                style={{ backgroundColor: t.accentSoft, borderColor: t.accent, color: t.accent }}
              >
                <BarChart3 size={13} />
                <span>{isEn ? 'Chart' : 'المخطط'}</span>
              </button>
            )}

            <div className="relative w-56">
              <Search
                size={14}
                className={`absolute ${isEn ? 'left-3' : 'right-3'} top-1/2 -translate-y-1/2`}
                style={{ color: t.textMuted }}
              />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder={isEn ? 'Search rep or cause...' : 'ابحث بالاسم أو السبب...'}
                className={`w-full ${isEn ? 'pl-8 pr-3' : 'pr-8 pl-3'} py-1.5 rounded-xl border text-xs font-semibold focus:outline-none`}
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
              />
            </div>
          </div>
        </div>

        {/* Table */}
        <div className="overflow-x-auto max-h-[600px]">
          <table className={`w-full ${isEn ? 'text-left' : 'text-right'} border-collapse`}>
            <thead className="text-xs sticky top-0 z-10" style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}>
              <tr>
                <th className="py-3.5 px-3 w-10">#</th>
                <th className="py-3.5 px-4">{isEn ? 'Sales Rep' : 'موظف السيلز'}</th>
                <th className="py-3.5 px-3">{isEn ? 'Status' : 'الحالة'}</th>
                <th className="py-3.5 px-4 min-w-[235px]">
                  {isLiveCurrent
                    ? isEn ? 'Target Progress & Daily Pace Line' : 'التقدم نحو التارجت وخط المسار اليومي'
                    : isEn ? 'Cycle Target Progress' : 'التقدم نحو تارجت الدورة'}
                </th>
                <th className="py-3.5 px-3">{paceColumnTitle}</th>
                <th className="py-3.5 px-3">{isEn ? 'Gap / Surplus' : 'الفجوة / الفائض'}</th>
                <th className="py-3.5 px-3">{isEn ? 'vs Team Avg' : 'عن متوسط السيلز'}</th>
                <th className="py-3.5 px-4 min-w-[250px]">{isEn ? 'Visible Root Causes (Leads / CR / AOV)' : 'الأسباب الظاهرة ومؤشرات الأداء'}</th>
              </tr>
            </thead>
            <tbody className="text-xs md:text-sm">
              {displayedRows.map((item, idx) => {
                const st = getStatusMeta(item.status);
                const StIcon = st.icon;
                const fillPct = Math.min(100, Math.max(0, item.attainmentPct));
                const markerPct = Math.min(98, Math.max(4, item.periodTarget > 0 ? (item.expectedToDate / item.periodTarget) * 100 : paceRatioPct));
                const isEditingThis = editingRepId === item.employeeId;

                return (
                  <tr
                    key={item.employeeId || idx}
                    className="border-b transition-colors"
                    style={{
                      backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                      borderColor: t.cardBorder,
                      color: t.textSecondary
                    }}
                  >
                    <td className="py-3.5 px-3 font-extrabold tabular-nums text-xs" style={{ color: t.textMuted }}>
                      {idx + 1}
                    </td>

                    {/* Rep Name + Actions */}
                    <td className="py-3.5 px-4">
                      <div className="flex items-center justify-between gap-2 min-w-[210px]">
                        <div className="min-w-0">
                          <div className="font-extrabold text-sm truncate flex items-center gap-1.5" style={{ color: t.textPrimary }}>
                            <span className="truncate">{item.employeeName}</span>
                            {item.Is_Active === false && (
                              <span
                                className="px-1.5 py-0.2 rounded-md text-[9px] font-black shrink-0"
                                style={{ backgroundColor: t.BerrySoft, color: t.berry }}
                              >
                                {isEn ? 'Inactive' : 'غير نشط'}
                              </span>
                            )}
                            {item.Is_Active !== false && item.Role_Group && item.Role_Group !== 'SALES' && (
                              <span
                                className="px-1.5 py-0.2 rounded-md text-[9px] font-black shrink-0"
                                style={{ backgroundColor: t.tealSoft, color: t.teal }}
                              >
                                {item.Role_Group === 'COORDINATOR'
                                  ? isEn ? 'Coordinator' : 'كوردينيتور'
                                  : item.Role_Group === 'DATA'
                                  ? 'Data Team'
                                  : item.Role_Group}
                              </span>
                            )}
                            {item.hasCustomTarget && (
                              <span
                                className="px-1.5 py-0.2 rounded-md text-[9px] font-black shrink-0"
                                style={{ backgroundColor: t.plumSoft, color: t.plum }}
                              >
                                {isEn ? 'Custom' : 'مخصص'}
                              </span>
                            )}
                          </div>
                          <div className="text-[10px] font-semibold truncate" style={{ color: t.textMuted }}>
                            {item.Coordinator_Name ? (
                              <span>
                                {isEn ? `Coord: ${item.Coordinator_Name}` : `كوردينيتور: ${item.Coordinator_Name}`} •{' '}
                              </span>
                            ) : null}
                            <span className="font-mono" dir="ltr">
                              {isEn ? `Stage ${item.assignedTier}` : `تارجت ${item.assignedTier}`}
                            </span>
                          </div>
                        </div>

                        <div className="flex items-center gap-1 shrink-0">
                          <button
                            type="button"
                            onClick={(e) => openRepTargetEditor(item, e)}
                            title={isEn ? 'Customize target / working days for this rep' : 'تخصيص تارجت أو أيام عمل لهذا الموظف'}
                            className="p-1.5 rounded-lg border cursor-pointer transition-all hover:scale-105"
                            style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textSecondary }}
                          >
                            <Edit3 size={12} />
                          </button>
                          <button
                            type="button"
                            onClick={(e) => onInspectAgent(item.employeeId, e)}
                            title={isEn ? 'Open Magic Eye Inspector' : 'فتح الفحص الكامل (Magic Eye)'}
                            className="px-2 py-1.5 rounded-lg border text-[11px] font-extrabold flex items-center gap-1 cursor-pointer transition-transform hover:scale-105"
                            style={{ backgroundColor: t.accentSoft, borderColor: t.accent, color: t.accent }}
                          >
                            <Eye size={12} />
                            <span>{isEn ? 'Inspect' : 'فحص'}</span>
                          </button>
                        </div>
                      </div>

                      {/* Inline Per-Rep Custom Target Popover */}
                      {isEditingThis && (
                        <div
                          className="mt-2 p-2.5 rounded-xl border space-y-2 animate-fade-up"
                          style={{ backgroundColor: t.inputBg, borderColor: t.accent }}
                        >
                          <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                            <select
                              value={repCustomDraft.tier}
                              onChange={(e) => setRepCustomDraft((d) => ({ ...d, tier: e.target.value }))}
                              className="px-2 py-1 rounded-lg border font-extrabold"
                              style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
                            >
                              <option value="A">Stage A ({fmtVal(effectiveTiers.A)})</option>
                              <option value="B">Stage B ({fmtVal(effectiveTiers.B)})</option>
                              <option value="C">Stage C ({fmtVal(effectiveTiers.C)})</option>
                              <option value="CUSTOM">{isEn ? 'Custom Value' : 'رقم مخصص'}</option>
                            </select>

                            {repCustomDraft.tier === 'CUSTOM' && (
                              <input
                                type="number"
                                min={1}
                                placeholder={unitLabel}
                                value={repCustomDraft.value}
                                onChange={(e) => setRepCustomDraft((d) => ({ ...d, value: e.target.value }))}
                                className="w-24 px-2 py-1 rounded-lg border font-bold tabular-nums"
                                style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
                              />
                            )}

                            <input
                              type="number"
                              min={1}
                              max={31}
                              placeholder={isEn ? 'Work days' : 'أيام العمل'}
                              value={repCustomDraft.workingDays}
                              onChange={(e) => setRepCustomDraft((d) => ({ ...d, workingDays: e.target.value }))}
                              className="w-24 px-2 py-1 rounded-lg border font-bold tabular-nums"
                              style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
                            />
                          </div>
                          <div className="flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => saveRepCustomTarget(item.employeeId)}
                              className="px-2.5 py-1 rounded-lg text-[10px] font-black cursor-pointer"
                              style={{ backgroundColor: t.good, color: '#FDFBF7' }}
                            >
                              {isEn ? 'Apply' : 'تطبيق'}
                            </button>
                            {item.hasCustomTarget && (
                              <button
                                type="button"
                                onClick={() => clearRepCustomTarget(item.employeeId)}
                                className="px-2 py-1 rounded-lg text-[10px] font-bold cursor-pointer"
                                style={{ backgroundColor: t.BerrySoft, color: t.berry }}
                              >
                                {isEn ? 'Reset' : 'إلغاء التخصيص'}
                              </button>
                            )}
                            <button
                              type="button"
                              onClick={() => setEditingRepId(null)}
                              className="px-2 py-1 rounded-lg text-[10px] font-bold cursor-pointer"
                              style={{ color: t.textMuted }}
                            >
                              {isEn ? 'Close' : 'إغلاق'}
                            </button>
                          </div>
                        </div>
                      )}
                    </td>

                    {/* Status Badge */}
                    <td className="py-3.5 px-3 whitespace-nowrap">
                      <span
                        className="px-2.5 py-1 rounded-xl text-[11px] font-black inline-flex items-center gap-1.5"
                        style={{ backgroundColor: st.bg, color: st.color }}
                      >
                        <StIcon size={12} />
                        <span>{st.label}</span>
                      </span>
                    </td>

                    {/* Animated Progress Track with Crisp Expected To-Date Vertical Pace Line */}
                    <td className="py-3.5 px-4">
                      <div className="space-y-1.5 min-w-[220px]">
                        <div className="flex items-center justify-between text-[11px] font-extrabold tabular-nums">
                          <span style={{ color: t.textPrimary }}>
                            {fmtVal(item.actualValue)} <span className="text-[10px] font-semibold" style={{ color: t.textMuted }}>{unitLabel}</span>
                          </span>
                          <span style={{ color: t.textMuted }}>
                            {isEn ? 'Exp:' : 'المتوقع:'}{' '}
                            <strong style={{ color: t.accent }}>{fmtVal(item.expectedToDate)}</strong> / {fmtVal(item.periodTarget)}
                          </span>
                        </div>

                        <div className="relative h-2.5 rounded-full overflow-visible" style={{ backgroundColor: t.inputBg }}>
                          <div className="w-full h-full rounded-full overflow-hidden">
                            <div
                              className="h-full rounded-full pacing-bar-fill"
                              style={{
                                width: `${fillPct}%`,
                                backgroundColor: st.color
                              }}
                            />
                          </div>
                          {/* Vertical Expected To-Date Pace Marker (only shown mid-cycle so end-of-month stays crisp) */}
                          {markerPct < 97 && (
                            <div
                              className="absolute -top-1 -bottom-1 w-[2.5px] rounded-full shadow-sm"
                              style={{
                                [isEn ? 'left' : 'right']: `${markerPct}%`,
                                backgroundColor: t.textPrimary
                              }}
                              title={`${isEn ? 'Expected To-Date' : 'خط المسار المتوقع اليوم'}: ${fmtVal(item.expectedToDate)} ${unitLabel}`}
                            />
                          )}
                        </div>

                        <div className="flex items-center justify-between text-[10px] font-bold tabular-nums" style={{ color: t.textMuted }}>
                          <span>
                            {isEn ? 'Full Target:' : 'من التارجت الكلي:'} <strong>{item.attainmentPct}%</strong>
                          </span>
                          {item.stageReached !== 'BELOW' && (
                            <span className="px-1.5 rounded font-black" style={{ backgroundColor: t.goodSoft, color: t.good }}>
                              ✓ {isEn ? `Stage ${item.stageReached}` : `تخطى ${item.stageReached}`}
                            </span>
                          )}
                        </div>
                      </div>
                    </td>

                    {/* Pacing % */}
                    <td className="py-3.5 px-3 whitespace-nowrap">
                      <span
                        className="text-base font-black tabular-nums"
                        style={{ color: st.color }}
                      >
                        {item.pacingPct}%
                      </span>
                    </td>

                    {/* Gap / Surplus */}
                    <td className="py-3.5 px-3 whitespace-nowrap">
                      {item.gapValue > 0 ? (
                        <span
                          className="px-2.5 py-1 rounded-xl text-xs font-black tabular-nums inline-flex items-center gap-1"
                          style={{ backgroundColor: t.BerrySoft, color: t.berry }}
                        >
                          <TrendingDown size={12} />
                          -{fmtVal(item.gapValue)} {unitLabel}
                        </span>
                      ) : (
                        <span
                          className="px-2.5 py-1 rounded-xl text-xs font-black tabular-nums inline-flex items-center gap-1"
                          style={{ backgroundColor: t.goodSoft, color: t.good }}
                        >
                          <TrendingUp size={12} />
                          +{fmtVal(Math.abs(item.gapValue))} {unitLabel}
                        </span>
                      )}
                    </td>

                    {/* vs Team Average */}
                    <td className="py-3.5 px-3 whitespace-nowrap">
                      <span
                        className="px-2 py-0.5 rounded-lg text-xs font-extrabold tabular-nums"
                        style={{
                          backgroundColor: item.vsTeamAvgPct >= 0 ? t.goodSoft : t.amberSoft,
                          color: item.vsTeamAvgPct >= 0 ? t.good : t.amber
                        }}
                      >
                        {item.vsTeamAvgPct >= 0 ? '▲ +' : '▼ '}
                        {item.vsTeamAvgPct}%
                      </span>
                    </td>

                    {/* Status-Aware Insights: Strengths for On-Track reps, Root Causes for Follow-up / Coaching reps */}
                    <td className="py-3.5 px-4">
                      <div className="flex flex-wrap items-center gap-1.5">
                        {item.status === 'on_track' ? (
                          item.strengths && item.strengths.length > 0 ? (
                            item.strengths.map((sg, sIdx) => {
                              const chipColor =
                                sg.tone === 'good' ? t.good : sg.tone === 'teal' ? t.teal : t.accent;
                              const chipBg =
                                sg.tone === 'good' ? t.goodSoft : sg.tone === 'teal' ? t.tealSoft : t.accentSoft;
                              return (
                                <span
                                  key={sIdx}
                                  title={isEn ? sg.detailEn : sg.detailAr}
                                  className="px-2 py-0.5 rounded-lg text-[10px] font-extrabold border cursor-help"
                                  style={{ backgroundColor: chipBg, borderColor: `${chipColor}44`, color: chipColor }}
                                >
                                  {isEn ? sg.labelEn : sg.labelAr}
                                </span>
                              );
                            })
                          ) : (
                            <span className="text-[11px] font-bold" style={{ color: t.good }}>
                              ✨ {isEn ? 'On track with balanced metrics' : 'أداء متوازن على المسار'}
                            </span>
                          )
                        ) : item.reasons && item.reasons.length > 0 ? (
                          item.reasons.map((rs, rIdx) => {
                            const chipColor =
                              rs.severity === 'high' ? t.berry : rs.severity === 'medium' ? t.amber : t.teal;
                            const chipBg =
                              rs.severity === 'high' ? t.BerrySoft : rs.severity === 'medium' ? t.amberSoft : t.tealSoft;
                            return (
                              <span
                                key={rIdx}
                                title={isEn ? rs.detailEn : rs.detailAr}
                                className="px-2 py-0.5 rounded-lg text-[10px] font-extrabold border cursor-help"
                                style={{ backgroundColor: chipBg, borderColor: `${chipColor}44`, color: chipColor }}
                              >
                                {isEn ? rs.labelEn : rs.labelAr}
                              </span>
                            );
                          })
                        ) : (
                          <span className="text-[11px] font-bold" style={{ color: t.good }}>
                            ✨ {isEn ? 'Healthy metrics across Leads, CR & AOV' : 'مؤشرات متوازنة (داتا + تحويل + AOV)'}
                          </span>
                        )}
                      </div>
                      <div className="text-[10px] font-semibold mt-1 tabular-nums" style={{ color: t.textMuted }}>
                        Leads: <strong>{item.Total_Leads.toLocaleString()}</strong> •{' '}
                        {isEn ? 'Stu CR:' : 'تحويل طلاب:'}{' '}
                        <strong>{item.Student_CR ?? item.Conversion_Rate}%</strong> • AOV:{' '}
                        <strong>{Math.round(item.AOV || 0)} {cur}</strong> • Bundles:{' '}
                        <strong>{item.Bundle_Pct || 0}%</strong>
                      </div>
                    </td>
                  </tr>
                );
              })}

              {displayedRows.length === 0 && (
                <tr>
                  <td colSpan={8} className="py-10 text-center text-xs font-bold" style={{ color: t.textMuted }}>
                    {isEn ? 'No sales reps match this status filter.' : 'لا يوجد موظفون مطابقون لهذا الفلتر.'}
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </section>
      </>
      )}
    </div>
  );
}
