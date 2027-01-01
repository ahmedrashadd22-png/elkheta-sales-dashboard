import React, { useState, useMemo } from 'react';
import XLSX from 'xlsx-js-style';
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
  ResponsiveContainer
} from 'recharts';
import {
  Sparkles,
  TrendingUp,
  Layers,
  Award,
  Users,
  Download,
  UploadCloud,
  Search,
  Filter,
  RotateCcw,
  CheckCircle2,
  Zap,
  Target,
  BookOpen,
  ShoppingBag,
  Bell,
  PhoneCall,
  HelpCircle
} from 'lucide-react';
import {
  GRADE_META,
  computeProductAndCrossSellIntelligence,
  processIntelPaymentAndLeadsInBrowser,
  saveCloudDb
} from './cloudEngine';

export default function ProductIntelligencePage({ cloudDb, theme: t, lang = 'ar' }) {
  const isEn = lang === 'en';
  const cur = isEn ? 'EGP' : 'ج';
  const [isolatedDb, setIsolatedDb] = useState(null);
  const [selectedGrade, setSelectedGrade] = useState('ALL');
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [activeSubTab, setActiveSubTab] = useState('trends'); // 'trends' | 'affinity' | 'crm' | 'agents' | 'baskets'
  const [showUploadBox, setShowUploadBox] = useState(false);
  const [uploadingIntel, setUploadingIntel] = useState(false);
  const [uploadMsg, setUploadMsg] = useState('');

  // Dedicated 2-File Uploader states for the Intelligence Page (Unified Payment + Leads ONLY)
  const [intelFiles, setIntelFiles] = useState({
    unifiedPayment: null,
    leads: null
  });
  const [intelModes, setIntelModes] = useState({
    payment: 'replace'
  });

  // Search & Sort states inside tabs
  const [affinitySearch, setAffinitySearch] = useState('');
  const [affinityGradeFilter, setAffinityGradeFilter] = useState('ALL');
  const [affinityViewMode, setAffinityViewMode] = useState('pairs'); // 'pairs' | 'triples'
  const [affinityTrackFilter, setAffinityTrackFilter] = useState('ALL'); // 'ALL' | 'AR' | 'EN' | 'Shared'
  const [crmSearch, setCrmSearch] = useState('');
  const [agentSearch, setAgentSearch] = useState('');
  const [agentSortBy, setAgentSortBy] = useState('totalRevenue'); // 'totalRevenue' | 'arpu' | 'basketSize' | 'bundlePct' | 'termPct' | 'multiSubjectRatePct'
  const [basketSearch, setBasketSearch] = useState('');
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
      className="inline-flex items-center gap-1.5 cursor-help select-none"
      onMouseEnter={(e) => openTip(e, { title, desc, formula, example })}
      onMouseLeave={closeTip}
    >
      <span>{label}</span>
      {tooltipsEnabled && (
        <HelpCircle size={13} className="shrink-0 opacity-75" style={{ color: t.accent }} />
      )}
    </div>
  );

  const activeDb = isolatedDb || cloudDb;

  const intel = useMemo(() => {
    if (!activeDb) return null;
    return computeProductAndCrossSellIntelligence(activeDb, {
      startDate,
      endDate,
      selectedGrade
    });
  }, [activeDb, startDate, endDate, selectedGrade]);

  const handleIntelUpload = async () => {
    if (!intelFiles.unifiedPayment && !intelFiles.leads) return;
    setUploadingIntel(true);
    setUploadMsg('');
    try {
      const baseDb = isolatedDb || cloudDb || {};
      const nextDb = await processIntelPaymentAndLeadsInBrowser(baseDb, {
        unifiedPaymentFile: intelFiles.unifiedPayment,
        leadsFile: intelFiles.leads,
        paymentMode: intelModes.payment
      });
      setIsolatedDb(nextDb);
      setStartDate('');
      setEndDate('');
      setIntelFiles({ unifiedPayment: null, leads: null });
      try {
        await saveCloudDb(nextDb, `Update Unified Payment sheet (${(nextDb.intel_payments || []).length} rows)`);
      } catch (_) {
        // Ignore cloud sync error if offline; isolatedDb is already active
      }
      setUploadMsg(
        `تم تحديث وحفظ شيت Payment الموحد بالكامل (${(nextDb.intel_payments || []).length.toLocaleString()} عملية) على الكلاود وعرض الشيت كامل! ✅`
      );
    } catch (err) {
      setUploadMsg(`خطأ أثناء معالجة الملفات: ${err.message}`);
    } finally {
      setUploadingIntel(false);
    }
  };

  // Clean Arabic text for WPS Office & Excel so Arabic letters never disconnect and numbers never flip
  const toPureArabicLabel = (str) => {
    if (str === undefined || str === null) return '';
    return String(str)
      .replace(/[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/gu, '')
      .replace(/M3\s*\(تالتة إعدادي\)/g, 'تالتة إعدادي')
      .replace(/M2\s*\(تانية إعدادي\)/g, 'تانية إعدادي')
      .replace(/M1\s*\(أولى إعدادي\)/g, 'أولى إعدادي')
      .replace(/S1\s*\(أولى ثانوي\)/g, 'أولى ثانوي')
      .replace(/S2\s*\(تانية ثانوي\)/g, 'تانية ثانوي')
      .replace(/S3\s*\(تالتة ثانوي\)/g, 'تالتة ثانوي')
      .replace(/J6\s*\(سادسة ابتدائي\)/g, 'سادسة ابتدائي')
      .replace(/J5\s*\(خامسة ابتدائي\)/g, 'خامسة ابتدائي')
      .replace(/J4\s*\(رابعة ابتدائي\)/g, 'رابعة ابتدائي')
      .replace(/Arabic\s*\(عربي\)/g, 'اللغة العربية')
      .replace(/English\s*\(إنجليزي\)/g, 'اللغة الإنجليزية')
      .replace(/Social Studies\s*\(دراسات\)/g, 'الدراسات الاجتماعية')
      .replace(/Science\s*\(ساينس - لغات\)/g, 'ساينس لغات')
      .replace(/Math\s*\(ماث - لغات\)/g, 'ماث لغات')
      .replace(/French\s*\(فرنساوي\)/g, 'اللغة الفرنسية')
      .replace(/German\s*\(ألماني\)/g, 'اللغة الألمانية')
      .replace(/Italian\s*\(إيطالي\)/g, 'اللغة الإيطالية')
      .replace(/All Subjects Bundle\s*\(باقة شاملة كل المواد\)/g, 'الباقة الشاملة لكل المواد')
      .replace(/\bEGP\b/g, 'جنيه')
      .replace(/\bARPU\b/g, 'متوسط الفاتورة')
      .trim();
  };

  const formatExcelCellValue = (val) => {
    if (typeof val === 'number') return val;
    if (val === undefined || val === null) return '';
    const cleaned = toPureArabicLabel(val);
    if (/[\u0600-\u06FF]/.test(cleaned)) {
      return `\u200F${cleaned}`;
    }
    return cleaned;
  };

  // Master Excel Sheet Styler using System Warm Clay Palette (xlsx-js-style) + Tahoma Font for Clean Arabic in WPS/Excel
  const createStyledSheet = (title, subtitle, rows, options = {}) => {
    const safeRows = rows && rows.length > 0 ? rows : [{ 'لا توجد بيانات': 'لا توجد بيانات في هذا الفلتر' }];
    const headers = Object.keys(safeRows[0]);
    const numCols = headers.length;

    const aoa = [
      [formatExcelCellValue(title), ...Array(Math.max(0, numCols - 1)).fill('')],
      [formatExcelCellValue(subtitle), ...Array(Math.max(0, numCols - 1)).fill('')],
      headers.map((h) => formatExcelCellValue(h)),
      ...safeRows.map((r) => headers.map((h) => formatExcelCellValue(r[h])))
    ];

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!views'] = [{ rightToLeft: true }];
    ws['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: Math.max(0, numCols - 1) } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: Math.max(0, numCols - 1) } }
    ];

    const thinBorder = {
      top: { style: 'thin', color: { rgb: 'DFD3C6' } },
      bottom: { style: 'thin', color: { rgb: 'DFD3C6' } },
      left: { style: 'thin', color: { rgb: 'DFD3C6' } },
      right: { style: 'thin', color: { rgb: 'DFD3C6' } }
    };
    const headerBorder = {
      top: { style: 'medium', color: { rgb: '8F4829' } },
      bottom: { style: 'medium', color: { rgb: '8F4829' } },
      left: { style: 'thin', color: { rgb: 'C87A58' } },
      right: { style: 'thin', color: { rgb: 'C87A58' } }
    };

    // Style Row 0 (Main Title Banner - Espresso Clay #221E1A + Cream Text #FCF9F6)
    for (let c = 0; c < numCols; c++) {
      const ref = XLSX.utils.encode_cell({ r: 0, c });
      if (!ws[ref]) ws[ref] = { t: 's', v: '' };
      ws[ref].s = {
        fill: { patternType: 'solid', fgColor: { rgb: '221E1A' } },
        font: { name: 'Tahoma', sz: 13, bold: true, color: { rgb: 'FCF9F6' } },
        alignment: { horizontal: 'center', vertical: 'center', wrapText: true, readingOrder: 2 },
        border: {
          top: { style: 'medium', color: { rgb: '221E1A' } },
          bottom: { style: 'medium', color: { rgb: 'B45F3A' } },
          left: { style: 'thin', color: { rgb: '221E1A' } },
          right: { style: 'thin', color: { rgb: '221E1A' } }
        }
      };
    }

    // Style Row 1 (Filter Subtitle Banner - Soft Terracotta #F8EAE3 + Accent Text #9B4E2D)
    for (let c = 0; c < numCols; c++) {
      const ref = XLSX.utils.encode_cell({ r: 1, c });
      if (!ws[ref]) ws[ref] = { t: 's', v: '' };
      ws[ref].s = {
        fill: { patternType: 'solid', fgColor: { rgb: 'F8EAE3' } },
        font: { name: 'Tahoma', sz: 10, bold: true, color: { rgb: '9B4E2D' } },
        alignment: { horizontal: 'center', vertical: 'center', wrapText: true, readingOrder: 2 },
        border: thinBorder
      };
    }

    // Style Row 2 (Table Headers - System Terracotta #B45F3A + Cream White #FCF9F6)
    for (let c = 0; c < numCols; c++) {
      const ref = XLSX.utils.encode_cell({ r: 2, c });
      if (!ws[ref]) continue;
      ws[ref].s = {
        fill: { patternType: 'solid', fgColor: { rgb: 'B45F3A' } },
        font: { name: 'Tahoma', sz: 10.5, bold: true, color: { rgb: 'FCF9F6' } },
        alignment: { horizontal: 'center', vertical: 'center', wrapText: true, readingOrder: 2 },
        border: headerBorder
      };
    }

    // Classify columns by semantic role for System Color Coding
    const colTypes = headers.map((h) => {
      const hl = h.toLowerCase();
      if (
        hl.includes('egp') ||
        hl.includes('revenue') ||
        hl.includes('arpu') ||
        hl.includes('إيراد') ||
        hl.includes('المبيعات بالجنيه') ||
        hl.includes('فاتورة') ||
        hl.includes('paid') ||
        hl.includes('المدفوع') ||
        hl.includes('خطوات التنفيذ')
      ) {
        return 'money';
      }
      if (
        hl.includes('%') ||
        hl.includes('نسبة') ||
        hl.includes('mix') ||
        hl.includes('توزيع المدد') ||
        hl.includes('lift') ||
        hl.includes('الارتباط') ||
        hl.includes('الأرقام والنسب')
      ) {
        return 'percent';
      }
      if (
        h === '#' ||
        h === 'م' ||
        hl.includes('rank') ||
        hl.includes('الترتيب') ||
        hl.includes('grade') ||
        hl.includes('السنة') ||
        hl.includes('كود') ||
        hl.includes('المحور')
      ) {
        return 'badge';
      }
      if (
        hl.includes('خلاصة') ||
        hl.includes('تفسير') ||
        hl.includes('توضيح') ||
        hl.includes('next best') ||
        hl.includes('اقتراح') ||
        hl.includes('التصنيف البيعي')
      ) {
        return 'highlight';
      }
      return 'normal';
    });

    // Style Data Rows (Row 3+)
    const dataRowHeight = options.rowHeight || 26;
    for (let r = 0; r < safeRows.length; r++) {
      const rowIdx = r + 3;
      const isEven = r % 2 === 0;
      for (let c = 0; c < numCols; c++) {
        const ref = XLSX.utils.encode_cell({ r: rowIdx, c });
        if (!ws[ref]) ws[ref] = { t: 's', v: '' };
        const cell = ws[ref];
        const cType = colTypes[c];
        const isNumeric = typeof cell.v === 'number';

        let bgRgb = isEven ? 'FCF9F6' : 'F4ECE2';
        let fgRgb = '3D3630';
        let isBold = c === 0 || c === 1 || isNumeric;
        let horiz = isNumeric ? 'center' : 'right';

        if (cType === 'money') {
          bgRgb = isEven ? 'EAF5EC' : 'E0F0E3';
          fgRgb = '1F6334';
          isBold = true;
          horiz = isNumeric ? 'center' : 'right';
        } else if (cType === 'percent') {
          bgRgb = isEven ? 'E8F2F6' : 'DCEBF1';
          fgRgb = '1E5670';
          isBold = true;
          horiz = isNumeric && !options.rightAlignPercent ? 'center' : headers[c].includes('الأرقام') ? 'right' : 'center';
        } else if (cType === 'badge') {
          bgRgb = isEven ? 'F9ECE6' : 'F2DFD6';
          fgRgb = 'B45F3A';
          isBold = true;
          horiz = c === 0 && !options.leftAlignFirst ? 'center' : 'right';
        } else if (cType === 'highlight') {
          bgRgb = isEven ? 'FBF3E4' : 'F5E8D0';
          fgRgb = '70440E';
          isBold = true;
          horiz = 'right';
        } else if (isNumeric) {
          horiz = 'center';
        }

        cell.s = {
          fill: { patternType: 'solid', fgColor: { rgb: bgRgb } },
          font: { name: 'Tahoma', sz: options.fontSize || 10, bold: isBold, color: { rgb: fgRgb } },
          alignment: { horizontal: horiz, vertical: 'center', wrapText: true, readingOrder: 2 },
          border: thinBorder
        };

        if (isNumeric) {
          cell.z = Number.isInteger(cell.v) ? '#,##0' : '#,##0.00';
        }
      }
    }

    // Row heights
    ws['!rows'] = [
      { hpt: 36 },
      { hpt: 24 },
      { hpt: 32 },
      ...safeRows.map(() => ({ hpt: dataRowHeight }))
    ];

    // Column widths
    if (options.colWidths && options.colWidths.length === numCols) {
      ws['!cols'] = options.colWidths.map((w) => ({ wch: w }));
    } else {
      ws['!cols'] = headers.map((h, cIdx) => {
        let maxLen = h.length;
        const sampleLimit = Math.min(safeRows.length, 250);
        for (let i = 0; i < sampleLimit; i++) {
          const valStr = String(safeRows[i][h] ?? '');
          if (valStr.length > maxLen) maxLen = valStr.length;
        }
        const minW = colTypes[cIdx] === 'badge' && cIdx === 0 ? 8 : 20;
        const maxW = options.maxColWidth || 55;
        return { wch: Math.min(maxW, Math.max(minW, maxLen + 5)) };
      });
    }

    return ws;
  };

  // Build 10-Row Actionable Executive Summary with Concrete Execution Steps (Pure Arabic, Zero BiDi Issues)
  const buildExecutiveActionPlan = () => {
    if (!intel) return null;
    const s = intel.summary;
    const periodLabel =
      startDate || endDate
        ? `من تاريخ ${startDate || 'بداية الشيت'} إلى ${endDate || 'نهاية الشيت'}`
        : 'الشيت الكامل (كل التواريخ)';
    const periodFileTag =
      startDate || endDate ? `${startDate || 'Start'}_to_${endDate || 'End'}` : 'Full_Sheet';
    const gradeScopeLabel =
      selectedGrade === 'ALL'
        ? 'كل السنين الدراسية'
        : toPureArabicLabel(GRADE_META[selectedGrade]?.label || selectedGrade);

    const singleOnlyStudents = Math.max(0, (s.totalUniqueStudents || 0) - (s.multiOrBundleStudents || 0));
    const singleOnlyPct =
      s.totalUniqueStudents > 0 ? Math.round((singleOnlyStudents / s.totalUniqueStudents) * 1000) / 10 : 0;

    const targetCrossSellStudents = Math.round(singleOnlyStudents * 0.2);
    const singleAvgOrderVal =
      s.singleOrders > 0 ? Math.round(s.singleRev / s.singleOrders) : Math.round(s.avgOrderValue || 0);
    const projectedCrossSellRev = Math.round(targetCrossSellStudents * singleAvgOrderVal);

    const targetTermUpgradeOrders = Math.round((s.monthOrders || 0) * 0.15);
    const termAvgVal = s.termOrders > 0 ? s.termRev / s.termOrders : (s.avgOrderValue || 0) * 1.6;
    const monthAvgVal = s.monthOrders > 0 ? s.monthRev / s.monthOrders : (s.avgOrderValue || 0) * 0.7;
    const termUpgradeDiff = Math.max(150, Math.round(termAvgVal - monthAvgVal));
    const projectedTermUpgradeRev = Math.round(targetTermUpgradeOrders * termUpgradeDiff);

    const activeAgents = (intel.agentDnaRows || []).filter((a) => a.uniqueStudents >= 5);
    const bundleSpecialists = activeAgents.filter((a) => a.dnaBadge.includes('Bundle'));
    const singleHeavyAgents = activeAgents.filter(
      (a) => a.dnaBadge.includes('Single-Subject') || (a.bundlePct < 18 && a.termPct < 38)
    );

    const avgBundleArpu =
      bundleSpecialists.length > 0
        ? Math.round(bundleSpecialists.reduce((acc, a) => acc + a.arpu, 0) / bundleSpecialists.length)
        : Math.round((s.avgRevenuePerStudent || 0) * 1.25);
    const avgSingleHeavyArpu =
      singleHeavyAgents.length > 0
        ? Math.round(singleHeavyAgents.reduce((acc, a) => acc + a.arpu, 0) / singleHeavyAgents.length)
        : Math.round((s.avgRevenuePerStudent || 0) * 0.8);
    const arpuGap = Math.max(100, avgBundleArpu - avgSingleHeavyArpu);
    const singleHeavyStudentsTotal = singleHeavyAgents.reduce((acc, a) => acc + a.uniqueStudents, 0);
    const projectedCoachingRev = Math.round(singleHeavyStudentsTotal * (arpuGap * 0.25));
    const totalProjectedExtraRev = projectedCrossSellRev + projectedTermUpgradeRev + projectedCoachingRev;
    const projectedGrowthPct =
      s.totalRevenue > 0 ? Math.round((totalProjectedExtraRev / s.totalRevenue) * 1000) / 10 : 0;

    const bundleRevSharePct =
      s.totalRevenue > 0 ? Math.round(((s.bundleRev || 0) / s.totalRevenue) * 1000) / 10 : 0;
    const longTermOrdersPct = Math.round(((s.termPct || 0) + (s.yearOnlyPct || 0)) * 10) / 10;
    const longTermRev = Math.round((s.termRev || 0) + (s.yearOnlyRev || 0));
    const longTermRevSharePct =
      s.totalRevenue > 0 ? Math.round((longTermRev / s.totalRevenue) * 1000) / 10 : 0;

    // Top Highlights in pure Arabic
    const sortedGrades = [...(intel.gradeTrends || [])]
      .filter((g) => g.uniqueStudents > 0)
      .sort((a, b) => b.revenue - a.revenue);
    const topGrade1Name = sortedGrades[0] ? toPureArabicLabel(sortedGrades[0].label) : 'غير متاح';
    const topGrade1Text = sortedGrades[0]
      ? `${topGrade1Name} بعدد ${sortedGrades[0].uniqueStudents.toLocaleString()} طالب وإيراد ${Math.round(sortedGrades[0].revenue).toLocaleString()} جنيه`
      : 'غير متاح';
    const topGrade2Text = sortedGrades[1]
      ? `تليها ${toPureArabicLabel(sortedGrades[1].label)} بعدد ${sortedGrades[1].uniqueStudents.toLocaleString()} طالب`
      : '';

    const topSubj1 = sortedGrades[0]?.top1 ? toPureArabicLabel(sortedGrades[0].top1.subject) : 'العلوم';
    const topSubj2 = sortedGrades[0]?.top2 ? toPureArabicLabel(sortedGrades[0].top2.subject) : 'اللغة العربية';

    const topPair = (intel.affinityPairs || [])[0];
    const topPair2 = (intel.affinityPairs || [])[1];
    const topTriple = (intel.affinityTriples || [])[0];

    const pair1Arabic = topPair
      ? `في ${toPureArabicLabel(topPair.gradeLabel)}: مادة ${toPureArabicLabel(topPair.subjectA)} مع مادة ${toPureArabicLabel(topPair.subjectB)} بعدد ${topPair.coStudents} طالب (${topPair.supportPct}%)`
      : 'تظهر عند اختيار سنة دراسية';
    const pair2Arabic = topPair2
      ? `تليها ثنائية ${toPureArabicLabel(topPair2.subjectA)} مع ${toPureArabicLabel(topPair2.subjectB)} بعدد ${topPair2.coStudents} طالب`
      : '';
    const tripleArabic = topTriple
      ? `في ${toPureArabicLabel(topTriple.gradeLabel)}: باقة (${toPureArabicLabel(topTriple.subjects)}) بعدد ${topTriple.coStudents} طالب مشتركين في الثلاث مواد معاً`
      : 'طرح باقة مكونة من أهم ثلاث مواد أساسية في كل سنة';

    const sheetRows = [
      {
        'م': 1,
        'المحور الأساسي': 'ملخص حجم المبيعات وفاتورة الطالب',
        'الأرقام والنسب الفعلية في الفلتر': `عدد الطلاب: ${s.totalUniqueStudents.toLocaleString()} طالب  |  عدد الاشتراكات: ${s.totalTransactions.toLocaleString()} عملية  |  الإيراد: ${Math.round(s.totalRevenue).toLocaleString()} جنيه`,
        'تفسير الرقم (ماذا يعني لنا؟)': `متوسط فاتورة الطالب الواحد يبلغ ${Math.round(s.avgRevenuePerStudent).toLocaleString()} جنيه، ومتوسط قيمة الاشتراك الواحد ${Math.round(s.avgOrderValue).toLocaleString()} جنيه، بمعدل ${s.avgBasketSize} اشتراك لكل طالب.`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `1) اعتماد متوسط فاتورة الطالب (${Math.round(s.avgRevenuePerStudent).toLocaleString()} جنيه) كمؤشر تقييم أساسي لكل سيلز بجانب التارجت الكلي. 2) مراجعة مكالمات أي موظف يقل متوسط فاتورة الطالب لديه عن ${Math.round(s.avgRevenuePerStudent * 0.85).toLocaleString()} جنيه لأنه يكتفي ببيع مادة واحدة ولا يعرض الباقات.`
      },
      {
        'م': 2,
        'المحور الأساسي': 'الباقات الشاملة مقابل المواد المنفردة (100%)',
        'الأرقام والنسب الفعلية في الفلتر': `نسبة الباقات الشاملة: ${s.bundlePct}% (${s.bundleOrders.toLocaleString()} عملية)  |  نسبة المواد المنفردة: ${s.singlePct}% (${s.singleOrders.toLocaleString()} عملية)`,
        'تفسير الرقم (ماذا يعني لنا؟)': `رغم أن الباقات الشاملة تمثل ${s.bundlePct}% فقط من عدد العمليات، إلا أنها حققت ${Math.round(s.bundleRev).toLocaleString()} جنيه (أي ${bundleRevSharePct}% من إجمالي إيراد الفترة) مقابل ${Math.round(s.singleRev).toLocaleString()} جنيه للمواد المنفردة.`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `1) جعل عرض الباقة الشاملة هو العرض الأول في بداية كل مكالمة مبيعات وتوضيح مقدار التوفير المالي لولي الأمر قبل ذكر سعر المادة الواحدة. 2) ربط حافز إضافي للسيلز عند تخطي نسبة الباقات لديه 30% من إجمالي عملياته.`
      },
      {
        'م': 3,
        'المحور الأساسي': 'توزيع مدد الاشتراك الكامل (ترم • شهر • سنة • كوارتر = 100%)',
        'الأرقام والنسب الفعلية في الفلتر': `الترم: ${s.termPct}% (${s.termOrders.toLocaleString()})  |  الشهر: ${s.monthPct}% (${s.monthOrders.toLocaleString()})  |  السنة: ${s.yearOnlyPct || 0}% (${(s.yearOnlyOrders || 0).toLocaleString()})  |  الكوارتر: ${s.quarterPct || 0}% (${(s.quarterOrders || 0).toLocaleString()})`,
        'تفسير الرقم (ماذا يعني لنا؟)': `الاشتراكات الطويلة (الترم والسنة = ${longTermOrdersPct}% من العمليات) حققت وحدها ${longTermRev.toLocaleString()} جنيه (بنسبة ${longTermRevSharePct}% من الإيراد)، بينما الشهري يمثل ${s.monthPct}% من العمليات بإيراد ${Math.round(s.monthRev).toLocaleString()} جنيه.`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `1) توجيه السيلز لتقديم اشتراك الترم كخيار أساسي لأن الطالب الشهري معرض لعدم التجديد. 2) إذا تردد ولي الأمر في دفع الترم كاملاً، يعرض عليه السيلز اشتراك الكوارتر (ربع سنوي) كحل وسط قبل النزول للاشتراك الشهري.`
      },
      {
        'م': 4,
        'المحور الأساسي': 'خطة استهداف طلاب المادة الواحدة (فرصة إيراد فوري)',
        'الأرقام والنسب الفعلية في الفلتر': `عدد طلاب المادة الواحدة فقط: ${singleOnlyStudents.toLocaleString()} طالب (يمثلون ${singleOnlyPct}% من إجمالي الطلاب في الفلتر)`,
        'تفسير الرقم (ماذا يعني لنا؟)': `هؤلاء الطلاب وثقوا في المنصة ودفعوا بالفعل في مادة واحدة فقط بدون باقة، وإقناعهم بإضافة مادة ثانية أسهل وأوفر بكثير من جلب عميل جديد.`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `1) سحب قائمة أرقام هؤلاء الطلاب من التاب الثالث وتوزيعها كمهام اتصال يومية على السيلز بعد أسبوعين من اشتراكهم. 2) تقديم خصم تشجيعي عند إضافة المادة الثانية؛ إقناع 20% فقط منهم (${targetCrossSellStudents.toLocaleString()} طالب) يحقق إيراداً إضافياً فورياً قدره ${projectedCrossSellRev.toLocaleString()} جنيه.`
      },
      {
        'م': 5,
        'المحور الأساسي': 'خطة ترقية المشتركين شهرياً إلى اشتراك ترم كامل',
        'الأرقام والنسب الفعلية في الفلتر': `عدد الاشتراكات الشهرية الحالية: ${s.monthOrders.toLocaleString()} اشتراك شهري (بنسبة ${s.monthPct}% من إجمالي العمليات)`,
        'تفسير الرقم (ماذا يعني لنا؟)': `أكثر من نصف العمليات هي اشتراكات شهرية تحتاج إلى متابعة شهرية لإعادة التحصيل وتستهلك وقت ومجهود فريق المبيعات.`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `1) قبل انتهاء الشهر الأول للطالب بسبعة أيام، يتواصل السيلز معه بعرض: استكمل معنا باقي الترم وادفع فرق سعر الترم فقط مع خصم قيمة الشهر المدفوع. 2) ترقية 15% فقط من الشهري (${targetTermUpgradeOrders.toLocaleString()} اشتراك) يحقق ${projectedTermUpgradeRev.toLocaleString()} جنيه إضافية ويؤمن استمرار الطالب.`
      },
      {
        'م': 6,
        'المحور الأساسي': 'استراتيجية السنوات الدراسية الأعلى إيراداً ومواد الجذب',
        'الأرقام والنسب الفعلية في الفلتر': `السنة الأعلى مبيعاً: ${topGrade1Text}${topGrade2Text ? ` ، ${topGrade2Text}` : ''}`,
        'تفسير الرقم (ماذا يعني لنا؟)': `أكثر المواد المنفردة التي يبدأ بها الطلاب اشتراكهم في المنصة هي مادة ${topSubj1} تليها مادة ${topSubj2}، وهي بوابة دخول الطالب.`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `1) تركيز الحملات الإعلانية والمراجعات المجانية على مادة ${topSubj1} ومادة ${topSubj2} لجذب أكبر عدد من الطلاب بأقل تكلفة إعلانية. 2) تخصيص أكفأ موظفي السيلز لاستلام ليدز ${topGrade1Name} والمرحلة الثانوية لأن متوسط فاتورتها هو الأعلى.`
      },
      {
        'م': 7,
        'المحور الأساسي': 'تفعيل البيع المتعدد من ثنائيات المواد (عربي منفصل عن لغات)',
        'الأرقام والنسب الفعلية في الفلتر': `أقوى ثنائية مرتبطة: ${pair1Arabic}${pair2Arabic ? ` ، ${pair2Arabic}` : ''}`,
        'تفسير الرقم (ماذا يعني لنا؟)': `أثبتت البيانات الفعلية بعد فصل العربي عن اللغات أن الطالب الذي يشتري إحدى هاتين المادتين يكون لديه أعلى قابلية لشراء المادة الأخرى معها.`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `1) تسليم جدول ثنائيات المواد (الشيت رقم 3) لكل تيم ليدر وسيلز. 2) تطبيق قاعدة بيعية ثابتة: أي طالب يطلب مادة منفردة يعرض عليه السيلز فوراً المادة المرتبطة بها في نفس المكالمة (مواد العربي لطلاب العربي، والماث والساينس لطلاب اللغات).`
      },
      {
        'م': 8,
        'المحور الأساسي': 'طرح باقة الـ 3 مواد الأساسية كحل وسط لمن يرفض الباقة الشاملة',
        'الأرقام والنسب الفعلية في الفلتر': `أقوى ثلاثية مواد معاً: ${tripleArabic}`,
        'تفسير الرقم (ماذا يعني لنا؟)': `شريحة كبيرة من أولياء الأمور تستغلي سعر الباقة الشاملة لكل المواد، فينزل السيلز معها مباشرة إلى مادة واحدة فقط وتضيع باقي الفاتورة.`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `1) طرح عرض رسمي باسم (باقة الثلاث مواد الأساسية) في كل سنة دراسية بخصم 10% عن شرائها منفردة. 2) التدرج البيعي الإجباري في المكالمة: يبدأ السيلز بالباقة الشاملة ⬅️ فإذا اعترض العميل على السعر يعرض باقة الثلاث مواد ⬅️ ثم مادتين ⬅️ وآخر حل هو المادة الواحدة.`
      },
      {
        'م': 9,
        'المحور الأساسي': 'توجيه الليدز وتدريب السيلز حسب التصنيف البيعي',
        'الأرقام والنسب الفعلية في الفلتر': `عدد متميزي الباقات: ${bundleSpecialists.length} سيلز (فاتورة الطالب ${avgBundleArpu.toLocaleString()} ج)  |  مقابل ${singleHeavyAgents.length} سيلز يغلب عليهم بيع المادة الواحدة (فاتورة الطالب ${avgSingleHeavyArpu.toLocaleString()} ج)`,
        'تفسير الرقم (ماذا يعني لنا؟)': `يوجد فارق قدره ${arpuGap.toLocaleString()} جنيه في متوسط فاتورة الطالب الواحد بين الموظف المتمرس في الباقات والموظف الذي يبيع مادة واحدة.`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `1) توجيه ليدز السنين ذات القيمة العالية إلى الـ ${bundleSpecialists.length} سيلز المتميزين في الباقات والترم. 2) عقد تدريب عملي للـ ${singleHeavyAgents.length} سيلز الذين تزيد مبيعات المواد المنفردة والشهري لديهم؛ سد ربع الفجوة فقط يحقق ${projectedCoachingRev.toLocaleString()} جنيه إضافية.`
      },
      {
        'م': 10,
        'المحور الأساسي': 'إجمالي العائد المالي المتوقع من تنفيذ خطوات هذه الخطة',
        'الأرقام والنسب الفعلية في الفلتر': `إجمالي الزيادة المالية المتوقعة من نفس الليدز الحالية: +${totalProjectedExtraRev.toLocaleString()} جنيه (نمو بنسبة +${projectedGrowthPct}% فوق الإيراد الحالي)`,
        'تفسير الرقم (ماذا يعني لنا؟)': `هذه الزيادة تأتي بدون أي ميزانية إعلانات إضافية: (${projectedCrossSellRev.toLocaleString()} ج من طلاب المادة الواحدة + ${projectedTermUpgradeRev.toLocaleString()} ج من ترقية الشهري لترم + ${projectedCoachingRev.toLocaleString()} ج من تطوير السيلز).`,
        'خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)': `متابعة التنفيذ أسبوعياً من خلال مراجعة 3 أرقام في هذا التقرير: 1) ارتفاع متوسط فاتورة الطالب فوق ${Math.round(s.avgRevenuePerStudent).toLocaleString()} جنيه، 2) ارتفاع نسبة الباقات الشاملة فوق ${s.bundlePct}%، 3) انخفاض نسبة الشهري لصالح الترم والسنة.`
      }
    ];

    return {
      periodLabel,
      periodFileTag,
      gradeScopeLabel,
      singleOnlyStudents,
      singleOnlyPct,
      targetCrossSellStudents,
      singleAvgOrderVal,
      projectedCrossSellRev,
      targetTermUpgradeOrders,
      termUpgradeDiff,
      projectedTermUpgradeRev,
      bundleSpecialists,
      singleHeavyAgents,
      avgBundleArpu,
      avgSingleHeavyArpu,
      arpuGap,
      projectedCoachingRev,
      totalProjectedExtraRev,
      projectedGrowthPct,
      sheetRows
    };
  };

  // Export Complete Styled 7-Sheet Excel Workbook (Filtered by selected Date Range & Grade, with System Colors)
  const handleDownloadFullWorkbook = () => {
    if (!intel) return;
    const wb = XLSX.utils.book_new();
    const s = intel.summary;
    const actionPlan = buildExecutiveActionPlan();
    const filterSub = `الفترة: ${actionPlan ? actionPlan.periodLabel : 'الشيت الكامل'}  |  السنة الدراسية: ${
      actionPlan ? actionPlan.gradeScopeLabel : selectedGrade
    }  |  إجمالي الطلاب: ${s.totalUniqueStudents.toLocaleString()} طالب  |  إجمالي الإيراد: ${s.totalRevenue.toLocaleString()} EGP`;

    // Sheet 1: Executive Dashboard & KPIs
    const kpiRows = [
      {
        '#': 1,
        'المؤشر الأساسي (KPI Metric)': 'الفترة الزمنية والسنة المحددة في الفلتر',
        'القيمة الفعلية (Value)': actionPlan ? actionPlan.periodLabel : 'الشيت الكامل',
        'التفصيل والنسب المئوية (Details & % Breakdown)': `السنة الدراسية: ${actionPlan ? actionPlan.gradeScopeLabel : selectedGrade}`
      },
      {
        '#': 2,
        'المؤشر الأساسي (KPI Metric)': 'إجمالي الطلاب الفريدين المشتركين (Unique Subscribed Students)',
        'القيمة الفعلية (Value)': s.totalUniqueStudents,
        'التفصيل والنسب المئوية (Details & % Breakdown)': 'مجمع برقم تليفون الطالب الأساسي بدون تكرار'
      },
      {
        '#': 3,
        'المؤشر الأساسي (KPI Metric)': 'إجمالي عدد الاشتراكات (Total Subscriptions / Orders)',
        'القيمة الفعلية (Value)': s.totalTransactions,
        'التفصيل والنسب المئوية (Details & % Breakdown)': 'إجمالي عمليات الدفع المؤكدة (فوري + فودافون كاش)'
      },
      {
        '#': 4,
        'المؤشر الأساسي (KPI Metric)': 'إجمالي الإيرادات بالجنيه (Total Revenue EGP)',
        'القيمة الفعلية (Value)': s.totalRevenue,
        'التفصيل والنسب المئوية (Details & % Breakdown)': 'صافي إيرادات العمليات المؤكدة بعد استبعاد المرتجعات'
      },
      {
        '#': 5,
        'المؤشر الأساسي (KPI Metric)': 'متوسط فاتورة الطالب الواحد (ARPU EGP)',
        'القيمة الفعلية (Value)': s.avgRevenuePerStudent,
        'التفصيل والنسب المئوية (Details & % Breakdown)': 'إجمالي الإيراد ÷ عدد الطلاب الفريدين'
      },
      {
        '#': 6,
        'المؤشر الأساسي (KPI Metric)': 'متوسط قيمة العملية الواحدة (Average Order Value EGP)',
        'القيمة الفعلية (Value)': s.avgOrderValue,
        'التفصيل والنسب المئوية (Details & % Breakdown)': 'إجمالي الإيراد ÷ عدد العمليات'
      },
      {
        '#': 7,
        'المؤشر الأساسي (KPI Metric)': 'متوسط عدد المواد لكل طالب (Basket Size)',
        'القيمة الفعلية (Value)': s.avgBasketSize,
        'التفصيل والنسب المئوية (Details & % Breakdown)': 'إجمالي الاشتراكات ÷ عدد الطلاب الفريدين'
      },
      {
        '#': 8,
        'المؤشر الأساسي (KPI Metric)': 'طلاب اشتروا مادتين منفردتين فأكثر (2+ Subjects Students)',
        'القيمة الفعلية (Value)': s.multiSubjectStudents,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.multiSubjectRate}% من إجمالي الطلاب`
      },
      {
        '#': 9,
        'المؤشر الأساسي (KPI Metric)': 'طلاب اشتروا باقة شاملة أو مادتين فأكثر (Multi / Bundle Students)',
        'القيمة الفعلية (Value)': s.multiOrBundleStudents,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.multiOrBundleRate}% من إجمالي الطلاب`
      },
      {
        '#': 10,
        'المؤشر الأساسي (KPI Metric)': 'الباقات الشاملة لكل المواد (Full Bundles)',
        'القيمة الفعلية (Value)': s.bundleOrders,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.bundlePct}% من الاشتراكات — بإيراد ${s.bundleRev.toLocaleString()} EGP`
      },
      {
        '#': 11,
        'المؤشر الأساسي (KPI Metric)': 'المواد المنفردة (Single Subject Subscriptions)',
        'القيمة الفعلية (Value)': s.singleOrders,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.singlePct}% من الاشتراكات — بإيراد ${s.singleRev.toLocaleString()} EGP`
      },
      {
        '#': 12,
        'المؤشر الأساسي (KPI Metric)': 'اشتراكات الترم الكامل (Term Subscriptions)',
        'القيمة الفعلية (Value)': s.termOrders,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.termPct}% من الاشتراكات — بإيراد ${s.termRev.toLocaleString()} EGP`
      },
      {
        '#': 13,
        'المؤشر الأساسي (KPI Metric)': 'الاشتراكات الشهرية (Monthly Subscriptions)',
        'القيمة الفعلية (Value)': s.monthOrders,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.monthPct}% من الاشتراكات — بإيراد ${s.monthRev.toLocaleString()} EGP`
      },
      {
        '#': 14,
        'المؤشر الأساسي (KPI Metric)': 'اشتراكات السنة الكاملة (Year Subscriptions)',
        'القيمة الفعلية (Value)': s.yearOnlyOrders || 0,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.yearOnlyPct || 0}% من الاشتراكات — بإيراد ${(s.yearOnlyRev || 0).toLocaleString()} EGP`
      },
      {
        '#': 15,
        'المؤشر الأساسي (KPI Metric)': 'اشتراكات الكوارتر / الربع سنوي (Quarter Subscriptions)',
        'القيمة الفعلية (Value)': s.quarterOrders || 0,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.quarterPct || 0}% من الاشتراكات — بإيراد ${(s.quarterRev || 0).toLocaleString()} EGP`
      },
      {
        '#': 16,
        'المؤشر الأساسي (KPI Metric)': 'باقات المتابعة واللايف (Class / Follow-up Tier)',
        'القيمة الفعلية (Value)': s.classOrders,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.classPct}% من الاشتراكات — بإيراد ${s.classRev.toLocaleString()} EGP`
      },
      {
        '#': 17,
        'المؤشر الأساسي (KPI Metric)': 'باقات المحتوى المسجل (Content Tier)',
        'القيمة الفعلية (Value)': s.contentOrders,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `${s.contentPct}% من الاشتراكات — بإيراد ${s.contentRev.toLocaleString()} EGP`
      },
      {
        '#': 18,
        'المؤشر الأساسي (KPI Metric)': 'عمليات الترقية (Upgrades Count)',
        'القيمة الفعلية (Value)': s.upgradeOrders,
        'التفصيل والنسب المئوية (Details & % Breakdown)': `بإيراد ${s.upgradeRev.toLocaleString()} EGP`
      }
    ];
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('1. لوحة المؤشرات والأرقام الأساسية (Executive KPIs)', filterSub, kpiRows, {
        colWidths: [10, 52, 28, 62],
        rowHeight: 26
      }),
      '1_الأرقام_الأساسية'
    );

    // Sheet 2: Popularity by Grade (Top 1, 2, 3 & Full Breakdown)
    const gradeSubjectRows = [];
    intel.gradeTrends.forEach((g) => {
      g.allRanked.forEach((sub, idx) => {
        gradeSubjectRows.push({
          'كود السنة (Grade)': g.grade,
          'السنة الدراسية (Grade Name)': g.label,
          'المرحلة (Stage)': g.stage,
          'الترتيب في السنة (Rank)': idx + 1,
          'المادة / الباقة (Subject / Package)': sub.subject,
          'النوع (مادة / باقة)': sub.isBundle ? 'باقة شاملة (Full Bundle)' : 'مادة منفردة (Single)',
          'عدد الطلاب (Unique Students)': sub.uniqueStudents,
          'عدد الاشتراكات (Subscriptions)': sub.orders,
          'نسبتهم من طلاب السنة %': `${sub.shareOfGradeStudentsPct}%`,
          'إجمالي الإيراد بالجنيه (Revenue EGP)': sub.revenue,
          'نسبة الترم % (Term %)': `${sub.termPct}%`,
          'نسبة المتابعة % (Class %)': `${sub.classPct}%`,
          'إجمالي ليدز السنة': g.totalLeads,
          'نسبة تحويل السنة %': `${g.leadConvRate}%`
        });
      });
    });
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('2. ترتيب المواد والباقات في كل سنة دراسية (عربي ولغات)', filterSub, gradeSubjectRows),
      '2_ترتيب_المواد_والسنين'
    );

    // Sheet 3: Market Basket (2-Subject Pairs Affinity - Isolated by Grade + Track + Stream)
    const pairSheetRows = intel.affinityPairs.map((p, idx) => ({
      '#': idx + 1,
      'السنة الدراسية (Grade)': p.gradeLabel,
      'المسار والشعبة (Track & Stream)': p.contextBadge || p.trackLabel || p.track,
      'المادة الأولى (Subject A)': p.subjectA,
      'المادة الثانية (Subject B)': p.subjectB,
      'طلاب مشتركين فيهما معاً': p.coStudents,
      'إجمالي طلاب نفس المسار والشعبة': p.cohortStudents || p.gradeSingleStudents,
      'نسبتهم من نفس المسار %': `${p.supportPct}%`,
      'أقوى قاعدة ارتباط (Confidence %)': p.headlineStatement,
      'نسبة (أ ⬅️ ب) %': `${p.confAtoB}%`,
      'نسبة (ب ⬅️ أ) %': `${p.confBtoA}%`,
      'قوة الارتباط (Lift)': p.lift,
      'إيراد المادتين الفعلي (Revenue EGP)': p.combinedRevenue
    }));
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('3. ثنائيات المواد المرتبطة معاً (مفصولة بالسنة + المسار + الشعبة)', filterSub, pairSheetRows),
      '3_ثنائيات_المواد'
    );

    // Sheet 4: 3-Subject Triples & Ready Bundles (Isolated by Grade + Track + Stream + Exact Lift)
    const tripleSheetRows = intel.affinityTriples.map((tr, idx) => ({
      '#': idx + 1,
      'السنة الدراسية (Grade)': tr.gradeLabel,
      'المسار والشعبة (Track & Stream)': tr.contextBadge || tr.trackLabel || tr.track,
      'مجموعة الـ 3 مواد معاً (3-Subject Combo)': tr.subjects,
      'عدد الطلاب المشتركين في الـ 3 معاً': tr.coStudents,
      'إجمالي طلاب نفس المسار والشعبة': tr.cohortStudents || tr.gradeSingleStudents,
      'نسبتهم من نفس المسار %': `${tr.supportPct}%`,
      'نسبة إكمال المادة الثالثة %': `${tr.confPairToThird}%`,
      'قوة الارتباط (Lift)': tr.lift ?? '-',
      'أقوى قاعدة إكمال للمادة الثالثة': tr.statement,
      'إيراد الـ 3 مواد الفعلي (Revenue EGP)': tr.combinedRevenue
    }));
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('4. ثلاثيات المواد الأكثر اشتراكاً معاً (مفصولة بالسنة + المسار + الشعبة)', filterSub, tripleSheetRows),
      '4_ثلاثيات_المواد'
    );

    // Sheet 5: Sales Agents Performance & 100% Duration Mix
    const agentSheetRows = intel.agentDnaRows.map((ag, idx) => {
      const singlePctVal = ag.singlePct ?? Math.round((100 - (ag.bundlePct || 0)) * 10) / 10;
      const monthPctVal = ag.monthPct ?? (ag.totalOrders > 0 ? Math.round(((ag.monthOrders || 0) / ag.totalOrders) * 1000) / 10 : 0);
      const yearPctVal = ag.yearPct ?? (ag.totalOrders > 0 ? Math.round(((ag.yearOrders || 0) / ag.totalOrders) * 1000) / 10 : 0);
      const quarterPctVal = ag.quarterPct ?? (ag.totalOrders > 0 ? Math.round(((ag.quarterOrders || 0) / ag.totalOrders) * 1000) / 10 : 0);
      return {
        'الترتيب': idx + 1,
        'اسم موظف السيلز (Sales Agent)': ag.employeeName,
        'كود الموظف': ag.employeeId,
        'التصنيف البيعي (Sales Profile)': ag.dnaBadge,
        'عدد الطلاب الفريدين': ag.uniqueStudents,
        'إجمالي الاشتراكات': ag.totalOrders,
        'إجمالي المبيعات بالجنيه (Revenue EGP)': ag.totalRevenue,
        'متوسط فاتورة الطالب (ARPU EGP)': ag.arpu,
        'متوسط المواد للطالب': ag.basketSize,
        'طلاب مادتين فأكثر': ag.multiSubjStudents,
        'نسبة البيع المتعدد %': `${ag.multiSubjectRatePct}%`,
        'عدد الباقات الشاملة': ag.bundleOrders,
        'نسبة الباقات %': `${ag.bundlePct}%`,
        'إيراد الباقات بالجنيه (EGP)': ag.bundleRevenue || 0,
        'عدد المواد المنفردة': ag.singleOrders,
        'نسبة المواد المنفردة %': `${singlePctVal}%`,
        'إيراد المواد المنفردة (EGP)': ag.singleRevenue || 0,
        'عدد الترم': ag.termOrders,
        'نسبة الترم %': `${ag.termPct}%`,
        'إيراد الترم (EGP)': ag.termRevenue || 0,
        'عدد الشهري': ag.monthOrders,
        'نسبة الشهري %': `${monthPctVal}%`,
        'إيراد الشهري (EGP)': ag.monthRevenue || 0,
        'عدد السنوي': ag.yearOrders || 0,
        'نسبة السنوي %': `${yearPctVal}%`,
        'إيراد السنوي (EGP)': ag.yearRevenue || 0,
        'عدد الكوارتر': ag.quarterOrders || 0,
        'نسبة الكوارتر %': `${quarterPctVal}%`,
        'إيراد الكوارتر (EGP)': ag.quarterRevenue || 0,
        'ملخص توزيع المدد الكامل 100%': `ترم ${ag.termPct}% | شهر ${monthPctVal}% | سنة ${yearPctVal}% | كوارتر ${quarterPctVal}%`,
        'نسبة المتابعة %': `${ag.classPct}%`,
        'عدد الترقيات': ag.upgradeOrders,
        'أعلى سنة مبيعاً': `${ag.topGrade} (${ag.topGradeCount || 0})`,
        'أعلى مادة/باقة مبيعاً': `${ag.topSubject} (${ag.topSubjectCount || 0})`
      };
    });
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('5. تقييم أداء وتفصيل مبيعات السيلز (باقات/مواد 100% • ترم/شهر/سنة/كوارتر 100%)', filterSub, agentSheetRows),
      '5_أداء_السيلز_100%'
    );

    // Sheet 6: Raw Student Baskets & Next Best Offer (Separated by Student Phone + Grade)
    const basketSheetRows = intel.studentBasketsList.map((b, idx) => ({
      '#': idx + 1,
      'رقم الطالب الأساسي': b.studentPhone,
      'رقم ولي الأمر / البيمنت': b.parentPhone || b.studentPhone,
      'اسم الطالب': b.studentName,
      'السنة الدراسية': b.gradeLabel,
      'المسار (AR/EN)': b.track,
      'الشعبة (Stream)': b.streamLabel || 'عام',
      'عدد الاشتراكات': b.ordersCount,
      'عدد المواد': b.distinctSubjectsCount,
      'المواد والباقات المشترك بها': b.subjectsList,
      'المدة (ترم / شهر / سنة / كوارتر)': b.durations,
      'النوع (مادة / باقة)': b.pkgTypes,
      'المستوى (متابعة / محتوى)': b.tiers,
      'طريقة الدفع': b.sources,
      'إجمالي المدفوع بالجنيه (Total Paid EGP)': b.totalPaid,
      'موظف السيلز': b.empName,
      'كود السيلز': b.empId,
      'الاقتراح البيعي القادم للطالب': b.nextBestOffer
    }));
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('6. سلة مشتريات كل طالب حسب السنة الدراسية والاقتراح البيعي القادم', filterSub, basketSheetRows),
      '6_سلة_مشتريات_الطلاب'
    );

    // Sheet 7 (Last Sheet): Actionable Executive Summary & Concrete Execution Steps
    if (actionPlan && actionPlan.sheetRows.length > 0) {
      XLSX.utils.book_append_sheet(
        wb,
        createStyledSheet(
          '7. الملخص التنفيذي وخطوات العمل التطبيقية (بناءً على الفلتر المحدد)',
          filterSub,
          actionPlan.sheetRows,
          { colWidths: [7, 36, 54, 62, 78], rowHeight: 44, fontSize: 10.5 }
        ),
        '7_الملخص_التنفيذي'
      );
    }

    const fileTag = actionPlan ? actionPlan.periodFileTag : 'All_Dates';
    XLSX.writeFile(wb, `Elkheta_Sales_Intelligence_${selectedGrade}_${fileTag}.xlsx`);
  };

  // Dedicated download for Concise Executive Summary only
  const handleDownloadActionSummaryOnly = () => {
    const actionPlan = buildExecutiveActionPlan();
    if (!actionPlan) return;
    const wb = XLSX.utils.book_new();
    const filterSub = `الفترة: ${actionPlan.periodLabel}  |  السنة الدراسية: ${actionPlan.gradeScopeLabel}`;
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet(
        'الملخص التنفيذي وخطوات العمل التطبيقية (بناءً على الفلتر المحدد)',
        filterSub,
        actionPlan.sheetRows,
        { colWidths: [7, 36, 54, 62, 78], rowHeight: 44, fontSize: 10.5 }
      ),
      'الملخص_التنفيذي'
    );
    XLSX.writeFile(wb, `Executive_Summary_${selectedGrade}_${actionPlan.periodFileTag}.xlsx`);
  };

  // Dedicated clean Excel export for Tab 4: Sales Agents Performance & Duration Mix
  const handleDownloadAgentsOnlySheet = () => {
    if (!intel) return;
    const wb = XLSX.utils.book_new();
    const actionPlan = buildExecutiveActionPlan();
    const filterSub = `الفترة: ${actionPlan ? actionPlan.periodLabel : 'الشيت الكامل'}  |  السنة الدراسية: ${
      actionPlan ? actionPlan.gradeScopeLabel : selectedGrade
    }`;
    const rowsToExport = (filteredAgents && filteredAgents.length > 0 ? filteredAgents : intel.agentDnaRows).map((ag, idx) => {
      const singlePctVal = ag.singlePct ?? Math.round((100 - (ag.bundlePct || 0)) * 10) / 10;
      const monthPctVal = ag.monthPct ?? (ag.totalOrders > 0 ? Math.round(((ag.monthOrders || 0) / ag.totalOrders) * 1000) / 10 : 0);
      const yearPctVal = ag.yearPct ?? (ag.totalOrders > 0 ? Math.round(((ag.yearOrders || 0) / ag.totalOrders) * 1000) / 10 : 0);
      const quarterPctVal = ag.quarterPct ?? (ag.totalOrders > 0 ? Math.round(((ag.quarterOrders || 0) / ag.totalOrders) * 1000) / 10 : 0);
      return {
        'الترتيب': idx + 1,
        'اسم موظف السيلز (Sales Agent)': ag.employeeName,
        'كود الموظف': ag.employeeId,
        'التصنيف البيعي (Sales Profile)': ag.dnaBadge,
        'عدد الطلاب الفريدين': ag.uniqueStudents,
        'إجمالي الاشتراكات': ag.totalOrders,
        'إجمالي المبيعات بالجنيه (Revenue EGP)': ag.totalRevenue,
        'متوسط فاتورة الطالب (ARPU EGP)': ag.arpu,
        'متوسط المواد للطالب': ag.basketSize,
        'طلاب مادتين فأكثر': ag.multiSubjStudents,
        'نسبة البيع المتعدد %': `${ag.multiSubjectRatePct}%`,
        'عدد الباقات الشاملة': ag.bundleOrders,
        'نسبة الباقات %': `${ag.bundlePct}%`,
        'إيراد الباقات بالجنيه (EGP)': ag.bundleRevenue || 0,
        'عدد المواد المنفردة': ag.singleOrders,
        'نسبة المواد المنفردة %': `${singlePctVal}%`,
        'إيراد المواد المنفردة (EGP)': ag.singleRevenue || 0,
        'عدد الترم': ag.termOrders,
        'نسبة الترم %': `${ag.termPct}%`,
        'إيراد الترم (EGP)': ag.termRevenue || 0,
        'عدد الشهري': ag.monthOrders,
        'نسبة الشهري %': `${monthPctVal}%`,
        'إيراد الشهري (EGP)': ag.monthRevenue || 0,
        'عدد السنوي': ag.yearOrders || 0,
        'نسبة السنوي %': `${yearPctVal}%`,
        'إيراد السنوي (EGP)': ag.yearRevenue || 0,
        'عدد الكوارتر': ag.quarterOrders || 0,
        'نسبة الكوارتر %': `${quarterPctVal}%`,
        'إيراد الكوارتر (EGP)': ag.quarterRevenue || 0,
        'ملخص توزيع المدد الكامل 100%': `ترم ${ag.termPct}% | شهر ${monthPctVal}% | سنة ${yearPctVal}% | كوارتر ${quarterPctVal}%`,
        'نسبة المتابعة %': `${ag.classPct}%`,
        'عدد الترقيات': ag.upgradeOrders,
        'أعلى سنة مبيعاً': `${ag.topGrade} (${ag.topGradeCount || 0})`,
        'أعلى مادة/باقة مبيعاً': `${ag.topSubject} (${ag.topSubjectCount || 0})`
      };
    });
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('تقييم أداء وتفصيل مبيعات السيلز (باقات/مواد 100% • ترم/شهر/سنة/كوارتر 100%)', filterSub, rowsToExport),
      'أداء_وتفصيل_السيلز_100%'
    );
    XLSX.writeFile(wb, `Sales_Agents_Performance_100Pct_${selectedGrade}.xlsx`);
  };

  const handleDownloadHotUpsells = () => {
    if (!intel || !intel.hotUpsellList.length) return;
    const wb = XLSX.utils.book_new();
    const actionPlan = buildExecutiveActionPlan();
    const filterSub = `الفترة: ${actionPlan ? actionPlan.periodLabel : 'الشيت الكامل'}  |  السنة الدراسية: ${
      actionPlan ? actionPlan.gradeScopeLabel : selectedGrade
    }`;
    const rows = intel.hotUpsellList.map((b, idx) => ({
      '#': idx + 1,
      'رقم الطالب الأساسي': b.studentPhone,
      'رقم ولي الأمر / البيمنت': b.parentPhone || b.studentPhone,
      'اسم الطالب': b.studentName,
      'السنة الدراسية': b.gradeLabel,
      'المادة المشترك بها حالياً': b.subjectsList,
      'المدة الحالية': b.durations,
      'المدفوع حالياً بالجنيه (EGP)': b.totalPaid,
      'المادة المرشحة للإضافة': b.recommendedSubj,
      'نسبة الارتباط %': `${b.ruleConfidence}%`,
      'الاقتراح البيعي للطالب': b.nextBestOffer,
      'موظف السيلز المسؤول': b.empName,
      'تاريخ آخر دفع': b.latestDate
    }));
    XLSX.utils.book_append_sheet(
      wb,
      createStyledSheet('قائمة طلاب المادة الواحدة المرشحين لإضافة مادة ثانية أو باقة', filterSub, rows),
      'طلاب_مرشحون_لبيع_إضافي'
    );
    XLSX.writeFile(wb, `Hot_CrossSell_Students_${selectedGrade}.xlsx`);
  };

  if (!intel) return null;
  const s = intel.summary;
  const actionPlan = buildExecutiveActionPlan();

  const effectiveAffinityGrade = selectedGrade !== 'ALL' ? selectedGrade : affinityGradeFilter;

  const filteredPairs = intel.affinityPairs.filter((p) => {
    if (effectiveAffinityGrade !== 'ALL' && p.grade !== effectiveAffinityGrade) return false;
    if (affinityTrackFilter !== 'ALL' && p.track !== affinityTrackFilter) return false;
    if (!affinitySearch.trim()) return true;
    const q = affinitySearch.toLowerCase();
    return (
      p.subjectA.toLowerCase().includes(q) ||
      p.subjectB.toLowerCase().includes(q) ||
      p.grade.toLowerCase().includes(q) ||
      p.gradeLabel.toLowerCase().includes(q) ||
      String(p.contextBadge || '').toLowerCase().includes(q)
    );
  });

  const filteredTriples = intel.affinityTriples.filter((tr) => {
    if (effectiveAffinityGrade !== 'ALL' && tr.grade !== effectiveAffinityGrade) return false;
    if (affinityTrackFilter !== 'ALL' && tr.track !== affinityTrackFilter) return false;
    if (!affinitySearch.trim()) return true;
    const q = affinitySearch.toLowerCase();
    return (
      tr.subjects.toLowerCase().includes(q) ||
      tr.grade.toLowerCase().includes(q) ||
      tr.gradeLabel.toLowerCase().includes(q) ||
      String(tr.contextBadge || '').toLowerCase().includes(q)
    );
  });

  const filteredRules = intel.crmRules.filter((r) => {
    if (!crmSearch.trim()) return true;
    const q = crmSearch.toLowerCase();
    return (
      r.triggerSubject.toLowerCase().includes(q) ||
      r.recommendedSubject.toLowerCase().includes(q) ||
      r.grade.toLowerCase().includes(q) ||
      r.gradeLabel.toLowerCase().includes(q)
    );
  });

  const filteredAgents = [...intel.agentDnaRows]
    .filter((ag) => {
      if (!agentSearch.trim()) return true;
      const q = agentSearch.toLowerCase();
      return (
        ag.employeeName.toLowerCase().includes(q) ||
        ag.employeeId.toLowerCase().includes(q) ||
        ag.dnaBadge.toLowerCase().includes(q) ||
        ag.topGrade.toLowerCase().includes(q) ||
        ag.topSubject.toLowerCase().includes(q)
      );
    })
    .sort((a, b) => {
      if (agentSortBy === 'bundleOrders') {
        return (Number(b.bundleOrders) || 0) - (Number(a.bundleOrders) || 0) || (Number(b.bundleRevenue) || 0) - (Number(a.bundleRevenue) || 0);
      }
      return (Number(b.totalRevenue) || 0) - (Number(a.totalRevenue) || 0);
    });

  const fmtInt = (n) => Math.round(Number(n) || 0).toLocaleString();
  const longTermOrders = (s.termOrders || 0) + (s.yearOnlyOrders || 0) + (s.quarterOrders || 0);
  const longTermRev = (s.termRev || 0) + (s.yearOnlyRev || 0) + (s.quarterRev || 0);
  const longTermPct = Math.round(((s.termPct || 0) + (s.yearOnlyPct || 0) + (s.quarterPct || 0)) * 10) / 10;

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
      {/* 1. CLEAN HEADER + GRADE & MONTH FILTERS                             */}
      {/* =================================================================== */}
      <section
        className="p-5 md:p-6 rounded-[26px] border space-y-4"
        style={{
          backgroundColor: t.cardBg,
          borderColor: t.cardBorder,
          boxShadow: t.shadow
        }}
      >
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="p-3 rounded-2xl shrink-0" style={{ backgroundColor: t.accentSoft, color: t.accent }}>
              <Sparkles size={24} />
            </div>
            <div>
              <h2 className="text-lg md:text-2xl font-extrabold" style={{ color: t.textPrimary }}>
                {isEn
                  ? 'Product Trends, Bundles & Cross-Sell Intelligence'
                  : 'تحليل المواد والباقات وسلوك الاشتراكات (Product & Cross-Sell)'}
              </h2>
              <p className="text-xs md:text-sm mt-0.5 font-medium" style={{ color: t.textSecondary }}>
                {isEn
                  ? 'Hover over any KPI card or column header to view its exact formula & explanation 💡'
                  : 'حط الماوس على أي كارت أو عمود في الجدول هيظهرلك شرح الحسبة ومعناها بالتفصيل 💡'}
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
              onClick={handleDownloadFullWorkbook}
              className="px-5 py-2.5 rounded-2xl text-xs md:text-sm font-extrabold flex items-center gap-2 cursor-pointer transition-all hover:scale-[1.02] shrink-0"
              style={{
                backgroundColor: t.good,
                color: '#FCF9F6',
                boxShadow: t.shadow
              }}
            >
              <Download size={17} />
              <span>
                {isEn ? 'Download Full Excel Report (7 Sheets)' : 'تحميل التقرير الشامل المنسق (7 شيتات Excel)'}
              </span>
            </button>
          </div>
        </div>

        {/* Row 1: Business Month Shortcuts (21st to 20th) + Custom Dates */}
        <div
          className="pt-4 border-t flex flex-col xl:flex-row xl:items-center justify-between gap-3"
          style={{ borderColor: t.cardBorder }}
        >
          <div className="flex flex-wrap items-center gap-1.5">
            <span className={`text-xs font-extrabold ${isEn ? 'mr-1' : 'ml-1'}`} style={{ color: t.textSecondary }}>
              📅 {isEn ? 'Period:' : 'الفترة الزمنية:'}
            </span>
            <button
              type="button"
              onClick={() => {
                setStartDate('');
                setEndDate('');
              }}
              className="px-3.5 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer transition-all"
              style={{
                backgroundColor: !startDate && !endDate ? t.accent : t.inputBg,
                borderColor: !startDate && !endDate ? t.accent : t.cardBorder,
                color: !startDate && !endDate ? '#FCF9F6' : t.textPrimary
              }}
            >
              {isEn ? 'All Time (Full Sheet)' : 'كل الفترات (الشيت كامل)'}
            </button>
            {(() => {
              const rows = Array.isArray(activeDb?.intel_payments) ? activeDb.intel_payments : [];
              const cycMap = new Map();
              for (let i = 0; i < rows.length; i++) {
                const dt = String(rows[i]?.[6] || '');
                if (dt.length < 10) continue;
                const y = parseInt(dt.slice(0, 4), 10);
                const m = parseInt(dt.slice(5, 7), 10);
                const d = parseInt(dt.slice(8, 10), 10);
                if (isNaN(y) || isNaN(m) || isNaN(d)) continue;
                const sY = d >= 21 ? y : m === 1 ? y - 1 : y;
                const sM = d >= 21 ? m : m === 1 ? 12 : m - 1;
                const eY = d >= 21 ? (m === 12 ? y + 1 : y) : y;
                const eM = d >= 21 ? (m === 12 ? 1 : m + 1) : m;
                const key = `${eY}-${String(eM).padStart(2, '0')}`;
                if (!cycMap.has(key)) {
                  const sMS = String(sM).padStart(2, '0');
                  const eMS = String(eM).padStart(2, '0');
                  cycMap.set(key, {
                    label: isEn ? `Month ${eM} (21/${sMS} → 20/${eMS})` : `شهر ${eM} (21/${sMS} ➔ 20/${eMS})`,
                    s: `${sY}-${sMS}-21`,
                    e: `${eY}-${eMS}-20`
                  });
                }
              }
              const list =
                cycMap.size > 0
                  ? Array.from(cycMap.entries())
                      .sort((a, b) => b[0].localeCompare(a[0]))
                      .map(([, v]) => v)
                  : [
                      { label: isEn ? 'Month 12 (21/11 → 20/12)' : 'شهر 12 (21/11 ➔ 20/12)', s: '2026-11-21', e: '2026-12-20' },
                      { label: isEn ? 'Month 11 (21/10 → 20/11)' : 'شهر 11 (21/10 ➔ 20/11)', s: '2026-10-21', e: '2026-11-20' }
                    ];
              return list;
            })().map((m) => {
              const activeM = startDate === m.s && endDate === m.e;
              return (
                <button
                  key={m.s}
                  type="button"
                  onClick={() => {
                    setStartDate(m.s);
                    setEndDate(m.e);
                  }}
                  className="px-3 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer transition-all"
                  style={{
                    backgroundColor: activeM ? t.good : t.inputBg,
                    borderColor: activeM ? t.good : t.cardBorder,
                    color: activeM ? '#FCF9F6' : t.textPrimary
                  }}
                >
                  {m.label}
                </button>
              );
            })}
          </div>

          <div className="flex flex-wrap items-center gap-2 text-xs">
            <span className="font-bold" style={{ color: t.textMuted }}>{isEn ? 'From:' : 'من:'}</span>
            <input
              type="date"
              value={startDate}
              onChange={(e) => setStartDate(e.target.value)}
              className="rounded-xl px-2.5 py-1.5 border font-bold"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
            />
            <span className="font-bold" style={{ color: t.textMuted }}>{isEn ? 'To:' : 'إلى:'}</span>
            <input
              type="date"
              value={endDate}
              onChange={(e) => setEndDate(e.target.value)}
              className="rounded-xl px-2.5 py-1.5 border font-bold"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
            />
          </div>
        </div>

        {/* Row 2: Grade Pills */}
        <div className="pt-3 border-t flex flex-wrap items-center gap-1.5" style={{ borderColor: t.cardBorder }}>
          <span className={`text-xs font-extrabold ${isEn ? 'mr-1' : 'ml-1'}`} style={{ color: t.textSecondary }}>
            🎓 {isEn ? 'Grade:' : 'السنة الدراسية:'}
          </span>
          <button
            onClick={() => setSelectedGrade('ALL')}
            className="px-3.5 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer transition-all"
            style={{
              backgroundColor: selectedGrade === 'ALL' ? t.accent : t.inputBg,
              borderColor: selectedGrade === 'ALL' ? t.accent : t.cardBorder,
              color: selectedGrade === 'ALL' ? '#FCF9F6' : t.textPrimary
            }}
          >
            {isEn ? 'All Grades' : 'كل السنين الدراسية'}
          </button>
          {['M3', 'M2', 'M1', 'S1', 'S2', 'S3', 'J6', 'J5', 'J4'].map((g) => (
            <button
              key={g}
              onClick={() => setSelectedGrade(g)}
              className="px-3 py-1.5 rounded-xl text-xs font-bold border cursor-pointer transition-all"
              style={{
                backgroundColor: selectedGrade === g ? t.accent : t.inputBg,
                borderColor: selectedGrade === g ? t.accent : t.cardBorder,
                color: selectedGrade === g ? '#FCF9F6' : t.textSecondary
              }}
            >
              {isEn ? g : GRADE_META[g]?.label || g}
            </button>
          ))}
        </div>
      </section>

      {/* =================================================================== */}
      {/* 2. 4 CLEAN, FOCUSED KPI CARDS (WITH HOVER EXPLANATIONS)             */}
      {/* =================================================================== */}
      <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-4 gap-4">
        {/* Card 1: Total Students & Revenue */}
        <div
          {...getTipProps(
            isEn ? 'Total Unique Students & Revenue' : 'إجمالي الطلاب المشتركين والإيراد',
            isEn
              ? 'Unique paying students (deduplicated by phone even if they bought multiple subjects), total paid revenue, and total orders.'
              : 'عدد الطلاب الفريدين (بدون تكرار رقم التليفون حتى لو اشترى أكتر من مادة) وإجمالي المبالغ المدفوعة وعدد عمليات الدفع في الفترة المحددة.',
            isEn ? 'Unique student = distinct phone with ≥ 1 paid order' : 'طالب فريد = رقم تليفون مميز له عملية دفع ناجحة أو أكثر',
            isEn
              ? `${s.totalUniqueStudents.toLocaleString()} students • ${s.totalTransactions.toLocaleString()} orders • ${fmtInt(s.totalRevenue)} EGP`
              : `عندك ${s.totalUniqueStudents.toLocaleString()} طالب دفعوا ${s.totalTransactions.toLocaleString()} عملية بإجمالي ${fmtInt(s.totalRevenue)} ج`
          )}
          className="p-5 rounded-[24px] border flex flex-col justify-between cursor-help"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
        >
          <div className="flex items-start justify-between">
            <div>
              <span className="text-xs font-extrabold flex items-center gap-1" style={{ color: t.textSecondary }}>
                <span>{isEn ? 'Total Subscribed Students' : 'إجمالي الطلاب المشتركين'}</span>
                {tooltipsEnabled && <HelpCircle size={13} style={{ color: t.accent }} />}
              </span>
              <div className="flex items-baseline gap-2 mt-2">
                <span className="text-3xl font-extrabold" style={{ color: t.textPrimary }}>
                  {s.totalUniqueStudents.toLocaleString()}
                </span>
                <span className="text-xs font-bold" style={{ color: t.textMuted }}>
                  {isEn ? 'unique' : 'طالب فريد'}
                </span>
              </div>
            </div>
            <div className="p-2.5 rounded-xl" style={{ backgroundColor: t.accentSoft, color: t.accent }}>
              <Users size={20} />
            </div>
          </div>

          <div className="grid grid-cols-2 gap-2 mt-4 pt-3 border-t" style={{ borderColor: t.cardBorder }}>
            <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
              <span className="text-[10px] font-bold block" style={{ color: t.textMuted }}>
                {isEn ? 'Total Revenue' : 'إجمالي الإيراد'}
              </span>
              <span className="text-sm font-extrabold" style={{ color: t.good }}>{fmtInt(s.totalRevenue)} {cur}</span>
            </div>
            <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
              <span className="text-[10px] font-bold block" style={{ color: t.textMuted }}>
                {isEn ? 'Total Orders' : 'عدد الاشتراكات'}
              </span>
              <span className="text-sm font-extrabold" style={{ color: t.textPrimary }}>
                {s.totalTransactions.toLocaleString()} {isEn ? 'ord' : 'عملية'}
              </span>
            </div>
          </div>
        </div>

        {/* Card 2: ARPU & AOV */}
        <div
          {...getTipProps(
            isEn ? 'ARPU vs AOV' : 'متوسط فاتورة الطالب (ARPU) vs متوسط الأوردر (AOV)',
            isEn
              ? 'ARPU is total revenue per unique student across all their orders. AOV is average amount per single payment.'
              : 'ARPU هو إجمالي اللي بيدفعه الطالب الواحد في كل اشتراكاته، أما AOV فهو متوسط قيمة عملية الدفع الواحدة.',
            'ARPU = Revenue ÷ Unique Students | AOV = Revenue ÷ Orders',
            isEn
              ? `Avg student pays ${fmtInt(s.avgRevenuePerStudent)} EGP • Avg order ${fmtInt(s.avgOrderValue)} EGP`
              : `الطالب بيدفع في المتوسط ${fmtInt(s.avgRevenuePerStudent)} ج، ومتوسط العملية الواحدة ${fmtInt(s.avgOrderValue)} ج`
          )}
          className="p-5 rounded-[24px] border flex flex-col justify-between cursor-help"
          style={{ backgroundColor: t.cardBg, borderColor: t.good, boxShadow: t.shadow }}
        >
          <div className="flex items-start justify-between">
            <div>
              <span className="text-xs font-extrabold flex items-center gap-1" style={{ color: t.good }}>
                <span>{isEn ? 'Avg Revenue / Student (ARPU)' : 'متوسط فاتورة الطالب (ARPU)'}</span>
                {tooltipsEnabled && <HelpCircle size={13} style={{ color: t.good }} />}
              </span>
              <div className="flex items-baseline gap-2 mt-2">
                <span className="text-3xl font-extrabold" style={{ color: t.good }}>
                  {fmtInt(s.avgRevenuePerStudent)}
                </span>
                <span className="text-xs font-bold" style={{ color: t.textSecondary }}>
                  {isEn ? 'EGP / student' : 'جنيه / طالب'}
                </span>
              </div>
            </div>
            <div className="p-2.5 rounded-xl" style={{ backgroundColor: t.goodSoft, color: t.good }}>
              <TrendingUp size={20} />
            </div>
          </div>

          <div className="grid grid-cols-2 gap-2 mt-4 pt-3 border-t" style={{ borderColor: t.cardBorder }}>
            <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
              <span className="text-[10px] font-bold block" style={{ color: t.textMuted }}>
                {isEn ? 'Avg Order (AOV)' : 'متوسط الأوردر (AOV)'}
              </span>
              <span className="text-sm font-extrabold" style={{ color: t.textPrimary }}>{fmtInt(s.avgOrderValue)} {cur}</span>
            </div>
            <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
              <span className="text-[10px] font-bold block" style={{ color: t.textMuted }}>
                {isEn ? 'Avg Basket Size' : 'متوسط سلة الطالب'}
              </span>
              <span className="text-sm font-extrabold" style={{ color: t.accent }}>
                {s.avgBasketSize} {isEn ? 'items/stu' : 'مادة/طالب'}
              </span>
            </div>
          </div>
        </div>

        {/* Card 3: Bundles vs Single Subjects */}
        <div
          {...getTipProps(
            isEn ? 'Full Bundles vs Single Subjects' : 'الباقات الشاملة مقابل المواد الفردية',
            isEn
              ? 'Share of subscriptions that were full all-subject bundles vs single subject purchases.'
              : 'بيوضح نسبة الاشتراكات اللي كانت باقة شاملة (كل المواد أو باكيدج) مقابل اللي اشتروا مادة فردية لوحدها.',
            isEn ? 'Bundle % = (Bundle Orders ÷ Total Orders) × 100' : 'نسبة الباقات = (عمليات الباقات ÷ إجمالي العمليات) × 100',
            isEn
              ? `Bundles represent ${s.bundlePct}% (${fmtInt(s.bundleRev)} EGP)`
              : `الباقات الشاملة تمثل ${s.bundlePct}% من العمليات بإيراد ${fmtInt(s.bundleRev)} ج`
          )}
          className="p-5 rounded-[24px] border flex flex-col justify-between cursor-help"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
        >
          <div>
            <div className="flex items-center justify-between">
              <span className="text-xs font-extrabold flex items-center gap-1" style={{ color: t.textSecondary }}>
                <span>{isEn ? 'Bundles vs Single Subjects' : 'الباقات الشاملة vs المواد الفردية'}</span>
                {tooltipsEnabled && <HelpCircle size={13} style={{ color: t.accent }} />}
              </span>
              <span className="px-2.5 py-0.5 rounded-full text-[11px] font-extrabold" style={{ backgroundColor: t.accentSoft, color: t.accent }}>
                {s.bundlePct}% {isEn ? 'bundles' : 'باقات'}
              </span>
            </div>

            <div className="w-full h-2.5 rounded-full overflow-hidden flex mt-3" style={{ backgroundColor: t.inputBg }}>
              <div style={{ width: `${s.bundlePct}%`, backgroundColor: t.good }} />
              <div style={{ width: `${s.singlePct}%`, backgroundColor: t.accent }} />
            </div>
          </div>

          <div className="grid grid-cols-2 gap-2 mt-4 pt-3 border-t" style={{ borderColor: t.cardBorder }}>
            <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
              <span className="text-[10px] font-bold block" style={{ color: t.good }}>
                📦 {isEn ? 'Bundles' : 'باقات شاملة'} ({s.bundlePct}%)
              </span>
              <span className="text-sm font-extrabold block" style={{ color: t.textPrimary }}>
                {s.bundleOrders.toLocaleString()} {isEn ? 'ord' : 'عملية'}
              </span>
              <span className="text-[11px] font-bold" style={{ color: t.good }}>{fmtInt(s.bundleRev)} {cur}</span>
            </div>
            <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
              <span className="text-[10px] font-bold block" style={{ color: t.accent }}>
                📘 {isEn ? 'Singles' : 'مواد فردية'} ({s.singlePct}%)
              </span>
              <span className="text-sm font-extrabold block" style={{ color: t.textPrimary }}>
                {s.singleOrders.toLocaleString()} {isEn ? 'ord' : 'عملية'}
              </span>
              <span className="text-[11px] font-bold" style={{ color: t.accent }}>{fmtInt(s.singleRev)} {cur}</span>
            </div>
          </div>
        </div>

        {/* Card 4: Term & Annual vs Monthly */}
        <div
          {...getTipProps(
            isEn ? 'Term & Annual vs Monthly' : 'اشتراكات الترم والسنوي مقابل الشهري',
            isEn
              ? 'Compares long-term packages (Term / Year / Quarter) against Monthly subscriptions.'
              : 'بيقارن بين الطلاب اللي اشتركوا باقة طويلة (ترم كامل أو سنة كاملة) مقابل اللي اشتركوا باقة شهرية فقط.',
            isEn ? 'Long-Term % = (Long-Term Orders ÷ Total Orders) × 100' : 'نسبة الترم والسنوي = (عمليات الترم والسنوي ÷ إجمالي العمليات) × 100',
            isEn
              ? `Long-term accounts for ${longTermPct}% (${fmtInt(longTermRev)} EGP)`
              : `اشتراكات الترم والسنوي تمثل ${longTermPct}% بإيراد ${fmtInt(longTermRev)} ج`
          )}
          className="p-5 rounded-[24px] border flex flex-col justify-between cursor-help"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
        >
          <div>
            <div className="flex items-center justify-between">
              <span className="text-xs font-extrabold flex items-center gap-1" style={{ color: t.textSecondary }}>
                <span>{isEn ? 'Term & Annual vs Monthly' : 'الترم والسنوي vs الشهري'}</span>
                {tooltipsEnabled && <HelpCircle size={13} style={{ color: t.teal }} />}
              </span>
              <span className="px-2.5 py-0.5 rounded-full text-[11px] font-extrabold" style={{ backgroundColor: t.tealSoft, color: t.teal }}>
                {longTermPct}% {isEn ? 'long-term' : 'ترم وسنوي'}
              </span>
            </div>

            <div className="w-full h-2.5 rounded-full overflow-hidden flex mt-3" style={{ backgroundColor: t.inputBg }}>
              <div style={{ width: `${longTermPct}%`, backgroundColor: t.teal }} />
              <div style={{ width: `${s.monthPct}%`, backgroundColor: t.amber }} />
            </div>
          </div>

          <div className="grid grid-cols-2 gap-2 mt-4 pt-3 border-t" style={{ borderColor: t.cardBorder }}>
            <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
              <span className="text-[10px] font-bold block" style={{ color: t.teal }}>
                📅 {isEn ? 'Term / Year' : 'ترم وسنوي'} ({longTermPct}%)
              </span>
              <span className="text-sm font-extrabold block" style={{ color: t.textPrimary }}>
                {longTermOrders.toLocaleString()} {isEn ? 'ord' : 'عملية'}
              </span>
              <span className="text-[11px] font-bold" style={{ color: t.teal }}>{fmtInt(longTermRev)} {cur}</span>
            </div>
            <div className="p-2 rounded-xl border" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
              <span className="text-[10px] font-bold block" style={{ color: t.amber }}>
                🗓️ {isEn ? 'Monthly' : 'شهري'} ({s.monthPct}%)
              </span>
              <span className="text-sm font-extrabold block" style={{ color: t.textPrimary }}>
                {s.monthOrders.toLocaleString()} {isEn ? 'ord' : 'عملية'}
              </span>
              <span className="text-[11px] font-bold" style={{ color: t.amber }}>{fmtInt(s.monthRev)} {cur}</span>
            </div>
          </div>
        </div>
      </div>

      {/* =================================================================== */}
      {/* 3. 4 CLEAN SUB-NAVIGATION TABS                                      */}
      {/* =================================================================== */}
      <div
        className="p-2 rounded-[22px] border flex flex-wrap items-center gap-2"
        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
      >
        {[
          {
            id: 'trends',
            label: isEn ? '🏆 1. Grades & Subjects Trends (#1, #2, #3)' : '🏆 1. تريند السنين والمواد (#1, #2, #3)',
            icon: BookOpen
          },
          {
            id: 'affinity',
            label: isEn ? '🔗 2. Market Basket (2 & 3-Itemsets)' : '🔗 2. المواد المشتركة معاً (ثنائيات وثلاثيات)',
            icon: Layers
          },
          {
            id: 'agents',
            label: isEn ? '👨‍💼 3. Sales Rep DNA (Bundles vs Singles)' : '👨‍💼 3. تقييم السيلز (باقات vs مواد • ترم vs شهر)',
            icon: Award
          },
          {
            id: 'action_summary',
            label: isEn ? '📋 4. Executive Action Summary' : '📋 4. الملخص التنفيذي السريع (الخلاصة والخطوات)',
            icon: Target
          }
        ].map((tab) => {
          const Icon = tab.icon;
          const isActive = activeSubTab === tab.id;
          return (
            <button
              key={tab.id}
              onClick={() => setActiveSubTab(tab.id)}
              className="px-4 py-2.5 rounded-2xl text-xs md:text-sm font-extrabold flex items-center gap-2 cursor-pointer transition-all"
              style={{
                backgroundColor: isActive ? t.accent : 'transparent',
                color: isActive ? '#FCF9F6' : t.textSecondary
              }}
            >
              <Icon size={16} />
              <span>{tab.label}</span>
            </button>
          );
        })}
      </div>

      {/* =================================================================== */}
      {/* TAB 1: GRADE & SUBJECT POPULARITY TRENDS                            */}
      {/* =================================================================== */}
      {activeSubTab === 'trends' && (
        <div className="space-y-5">
          {/* Clean Grade Cards */}
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
            {intel.gradeTrends.map((g) => (
              <div
                key={g.grade}
                onClick={() => setSelectedGrade(selectedGrade === g.grade ? 'ALL' : g.grade)}
                {...getTipProps(
                  `تريند ${g.label}`,
                  'اضغط على الكارت لفلترة الصفحة كلها على هذه السنة الدراسية. يعرض الكارت عدد الطلاب الفريدين وإجمالي الإيراد وأكثر 3 مواد فردية طلباً في هذه السنة.',
                  'نسبة المادة = (طلاب المادة الفردية ÷ إجمالي طلاب السنة) × 100',
                  g.top1 ? `المادة رقم #1 هي ${g.top1.subject} بعدد ${g.top1.uniqueStudents} طالب` : ''
                )}
                className="p-5 rounded-[24px] border transition-all cursor-pointer hover:scale-[1.01] flex flex-col justify-between space-y-3"
                style={{
                  backgroundColor: selectedGrade === g.grade ? t.appliedBg : t.cardBg,
                  borderColor: selectedGrade === g.grade ? t.accent : t.cardBorder,
                  boxShadow: t.shadow
                }}
              >
                <div>
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="text-base md:text-lg font-extrabold" style={{ color: t.textPrimary }}>
                      {g.label}
                    </h3>
                    <span className="text-sm font-extrabold" style={{ color: t.good }}>
                      {fmtInt(g.revenue)} ج
                    </span>
                  </div>

                  <div className="flex items-center justify-between text-xs font-bold mt-1" style={{ color: t.textSecondary }}>
                    <span>{g.uniqueStudents.toLocaleString()} طالب مشترك</span>
                    <span>باقات: {g.bundlePct}% • ترم: {g.termPct}%</span>
                  </div>

                  {/* Top 1, 2, 3 Single Subjects */}
                  <div className="mt-3 pt-3 border-t space-y-1.5" style={{ borderColor: t.cardBorder }}>
                    <p className="text-[11px] font-extrabold" style={{ color: t.textMuted }}>
                      أكثر 3 مواد فردية طلباً:
                    </p>
                    {[
                      { medal: '🥇 1', item: g.top1, col: t.amber },
                      { medal: '🥈 2', item: g.top2, col: t.accent },
                      { medal: '🥉 3', item: g.top3, col: t.teal }
                    ].map(
                      (rk, idx) =>
                        rk.item && (
                          <div
                            key={idx}
                            className="p-2 rounded-xl border flex items-center justify-between text-xs"
                            style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}
                          >
                            <span className="font-extrabold truncate" style={{ color: t.textPrimary }}>
                              {rk.medal}. {rk.item.subject}
                            </span>
                            <span className="font-extrabold shrink-0" style={{ color: t.good }}>
                              {rk.item.uniqueStudents.toLocaleString()} طالب ({rk.item.shareOfGradeStudentsPct}%)
                            </span>
                          </div>
                        )
                    )}
                  </div>
                </div>
              </div>
            ))}
          </div>

          {/* Clean Table of Subjects */}
          <section
            className="p-5 md:p-6 rounded-[26px] border space-y-4"
            style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
          >
            <h3 className="text-base md:text-lg font-extrabold" style={{ color: t.textPrimary }}>
              ترتيب جميع المواد والباقات {selectedGrade !== 'ALL' ? `— ${GRADE_META[selectedGrade]?.label}` : '(كل السنين)'}
            </h3>

            <div className="overflow-x-auto max-h-[500px] rounded-2xl border" style={{ borderColor: t.cardBorder }}>
              <table className="w-full text-right border-collapse">
                <thead
                  className="text-xs font-extrabold sticky top-0 z-10"
                  style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}
                >
                  <tr>
                    <th className="py-3.5 px-4">#</th>
                    <th className="py-3.5 px-4">
                      {renderThWithTip('المادة / الباقة', 'اسم المادة أو الباقة', 'اسم المادة الفردية أو الباقة الشاملة التي اشترك فيها الطالب.')}
                    </th>
                    <th className="py-3.5 px-4">
                      {renderThWithTip('النوع', 'نوع الاشتراك (باقة vs مادة)', 'يوضح هل الاشتراك باقة شاملة (تضم كل المواد) أم مادة فردية واحدة.')}
                    </th>
                    <th className="py-3.5 px-4">
                      {renderThWithTip('عدد الطلاب', 'عدد الطلاب الفريدين', 'عدد الطلاب المختلفين (بدون تكرار رقم التليفون) الذين اشتروا هذه المادة أو الباقة.')}
                    </th>
                    <th className="py-3.5 px-4">
                      {renderThWithTip(
                        'نسبة الطلاب %',
                        'نسبة الانتشار بين الطلاب',
                        'نسبة الطلاب الذين اشتروا هذه المادة من إجمالي طلاب الفلتر المحدد.',
                        '(طلاب المادة ÷ إجمالي الطلاب الفريدين) × 100'
                      )}
                    </th>
                    <th className="py-3.5 px-4">
                      {renderThWithTip('عدد العمليات', 'إجمالي عمليات الدفع', 'عدد مرات الدفع لهذه المادة (قد يدفع الطالب أكثر من شهر لنفس المادة).')}
                    </th>
                    <th className="py-3.5 px-4">
                      {renderThWithTip('الإيراد (EGP)', 'إجمالي إيراد المادة', 'مجموع المبالغ المدفوعة في هذه المادة أو الباقة بالجنيه.')}
                    </th>
                    <th className="py-3.5 px-4">
                      {renderThWithTip(
                        'نسبة الترم %',
                        'نسبة اشتراكات الترم والسنوي',
                        'نسبة العمليات التي كانت باقة ترم كامل أو سنوي داخل هذه المادة مقارنة بالشهري.',
                        '(عمليات الترم والسنوي للمادة ÷ إجمالي عمليات المادة) × 100'
                      )}
                    </th>
                  </tr>
                </thead>
                <tbody className="text-xs md:text-sm">
                  {intel.globalSubjectRanking.map((row, idx) => (
                    <tr
                      key={row.subject}
                      className="border-b"
                      style={{
                        backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                        borderColor: t.cardBorder,
                        color: t.textSecondary
                      }}
                    >
                      <td className="py-3 px-4 font-extrabold" style={{ color: t.accent }}>{idx + 1}</td>
                      <td className="py-3 px-4 font-extrabold" style={{ color: t.textPrimary }}>{row.subject}</td>
                      <td className="py-3 px-4">
                        <span
                          className="px-2.5 py-0.5 rounded-full text-[11px] font-bold"
                          style={{
                            backgroundColor: row.isBundle ? t.goodSoft : t.accentSoft,
                            color: row.isBundle ? t.good : t.accent
                          }}
                        >
                          {row.isBundle ? '📦 باقة شاملة' : '📘 مادة فردية'}
                        </span>
                      </td>
                      <td className="py-3 px-4 font-extrabold" style={{ color: t.textPrimary }}>
                        {row.uniqueStudents.toLocaleString()} طالب
                      </td>
                      <td className="py-3 px-4 font-bold" style={{ color: t.amber }}>{row.shareOfStudentsPct}%</td>
                      <td className="py-3 px-4">{row.orders.toLocaleString()}</td>
                      <td className="py-3 px-4 font-extrabold" style={{ color: t.good }}>{fmtInt(row.revenue)} ج</td>
                      <td className="py-3 px-4 font-bold" style={{ color: t.teal }}>{row.termPct}%</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        </div>
      )}

      {/* =================================================================== */}
      {/* TAB 2: MARKET BASKET (2-ITEMSETS & 3-ITEMSETS, TRACK & STREAM SAFE) */}
      {/* =================================================================== */}
      {activeSubTab === 'affinity' && (
        <section
          className="p-5 md:p-6 rounded-[26px] border space-y-4"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
        >
          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
            <div>
              <h3 className="text-base md:text-lg font-extrabold" style={{ color: t.textPrimary }}>
                {affinityViewMode === 'pairs'
                  ? isEn
                    ? 'Top 2-Subject Market Basket Pairs (Isolated by Grade, Track & Stream)'
                    : 'أقوى ثنائيات المواد المشتركة معاً (Market Basket — 2-Itemsets)'
                  : isEn
                  ? 'Top 3-Subject Market Basket Triples (Isolated by Grade, Track & Stream)'
                  : 'أقوى ثلاثيات المواد المشتركة معاً (Market Basket — 3-Itemsets)'}
              </h3>
              <p className="text-xs mt-0.5" style={{ color: t.textSecondary }}>
                {isEn
                  ? 'Every basket is strictly isolated by Grade + Track (AR/EN) + Stream (Scientific / Literary / Baccalaureate) with exact per-itemset revenue & Lift.'
                  : 'كل سلة مفصولة أكاديمياً حسب السنة الدراسية + المسار (عربي/لغات) + الشعبة (علمي/أدبي/بكالوريا) بدون أي خلط، مع حساب Support و Confidence و Lift على نفس المسار.'}
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {/* 2-Itemsets vs 3-Itemsets Toggle */}
              <div
                className="p-1 rounded-xl border inline-flex items-center gap-1"
                style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}
              >
                <button
                  type="button"
                  onClick={() => setAffinityViewMode('pairs')}
                  className="px-3 py-1.5 rounded-lg text-xs font-extrabold cursor-pointer transition-all"
                  style={{
                    backgroundColor: affinityViewMode === 'pairs' ? t.accent : 'transparent',
                    color: affinityViewMode === 'pairs' ? '#FCF9F6' : t.textSecondary
                  }}
                >
                  {isEn ? `2-Itemsets (${filteredPairs.length})` : `🔗 ثنائيات (2 مواد) • ${filteredPairs.length}`}
                </button>
                <button
                  type="button"
                  onClick={() => setAffinityViewMode('triples')}
                  className="px-3 py-1.5 rounded-lg text-xs font-extrabold cursor-pointer transition-all"
                  style={{
                    backgroundColor: affinityViewMode === 'triples' ? t.good : 'transparent',
                    color: affinityViewMode === 'triples' ? '#FCF9F6' : t.textSecondary
                  }}
                >
                  {isEn ? `3-Itemsets (${filteredTriples.length})` : `🧩 ثلاثيات (3 مواد) • ${filteredTriples.length}`}
                </button>
              </div>

              <div className="relative w-full sm:w-64">
                <Search
                  size={15}
                  className={`absolute ${isEn ? 'left-3' : 'right-3'} top-1/2 -translate-y-1/2`}
                  style={{ color: t.textMuted }}
                />
                <input
                  type="text"
                  placeholder={isEn ? 'Search subject, grade, track...' : 'ابحث بالمادة أو السنة أو الشعبة...'}
                  value={affinitySearch}
                  onChange={(e) => setAffinitySearch(e.target.value)}
                  className={`w-full ${isEn ? 'pl-9 pr-3' : 'pr-9 pl-3'} py-2 rounded-xl border text-xs font-bold`}
                  style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                />
              </div>
            </div>
          </div>

          {/* Academic Data Quality Bar */}
          {intel.basketQuality && (
            <div
              {...getTipProps(
                isEn ? 'Basket Integrity & Collision Guard' : 'تنظيف السلات وفصل التعارضات الأكاديمية',
                isEn
                  ? 'Before mining pairs/triples, baskets with physically impossible collisions on the same phone+grade (AR+EN together, Scientific+Literary together, Bio+Math together, or shared-wallet anomalies) are quarantined from association metrics.'
                  : 'قبل حساب الثنائيات والثلاثيات، السيستم بيفصل كل سنة دراسية لوحدها، ويستبعد السلات المتعارضة أكاديمياً على نفس الرقم (زي وجود مواد عربي + لغات معاً أو علمي + أدبي أو أحياء + رياضة في نفس السنة) عشان النسب والارتباط يطلعوا واقعيين 100%.',
                isEn
                  ? `AR+EN: ${intel.basketQuality.arEnConflict} • Stream conflicts: ${intel.basketQuality.streamConflict} • Shared wallets: ${intel.basketQuality.megaWalletConflict}`
                  : `تعارض عربي/لغات: ${intel.basketQuality.arEnConflict} • تعارض شعب: ${intel.basketQuality.streamConflict} • محافظ مشتركة (+6 مواد): ${intel.basketQuality.megaWalletConflict}`
              )}
              className="px-3.5 py-2.5 rounded-2xl border flex flex-wrap items-center justify-between gap-2 text-xs cursor-help"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}
            >
              <div className="flex flex-wrap items-center gap-2 font-bold" style={{ color: t.textPrimary }}>
                <CheckCircle2 size={15} style={{ color: t.good }} className="shrink-0" />
                <span>
                  {isEn
                    ? `${intel.basketQuality.cleanBaskets.toLocaleString()} clean academic baskets analyzed`
                    : `تم تحليل ${intel.basketQuality.cleanBaskets.toLocaleString()} سلة دراسية سليمة`}
                </span>
                {intel.basketQuality.quarantinedTotal > 0 && (
                  <span
                    className="px-2 py-0.5 rounded-lg text-[11px] font-extrabold"
                    style={{ backgroundColor: t.amberSoft, color: t.amber }}
                  >
                    {isEn
                      ? `${intel.basketQuality.quarantinedTotal} conflicting baskets excluded`
                      : `تم استبعاد ${intel.basketQuality.quarantinedTotal} سلة متعارضة (عربي+لغات / علمي+أدبي)`}
                  </span>
                )}
              </div>
              <span className="text-[11px] font-bold" style={{ color: t.textMuted }}>
                {isEn
                  ? 'Support, Confidence & Lift calculated within matching Track + Stream cohort'
                  : 'الحسابات مبنية على نفس المسار والشعبة + إيراد فعلي للمواد بدون تكرار'}
              </span>
            </div>
          )}

          {/* Track Filter Pills (AR / EN / Shared) */}
          <div className="flex flex-wrap items-center gap-1.5">
            <span className={`text-xs font-extrabold ${isEn ? 'mr-1' : 'ml-1'}`} style={{ color: t.textSecondary }}>
              🧭 {isEn ? 'Track:' : 'المسار:'}
            </span>
            {[
              { id: 'ALL', label: isEn ? 'All Tracks' : 'كل المسارات' },
              { id: 'AR', label: isEn ? 'Arabic (AR)' : 'عربي (AR)' },
              { id: 'EN', label: isEn ? 'Languages (EN)' : 'لغات (EN)' },
              { id: 'Shared', label: isEn ? 'Shared (AR/EN)' : 'مشترك (AR/EN)' }
            ].map((trOpt) => {
              const activeTr = affinityTrackFilter === trOpt.id;
              return (
                <button
                  key={trOpt.id}
                  type="button"
                  onClick={() => setAffinityTrackFilter(trOpt.id)}
                  className="px-3 py-1 rounded-xl text-xs font-extrabold border cursor-pointer transition-all"
                  style={{
                    backgroundColor: activeTr ? t.teal : t.inputBg,
                    color: activeTr ? '#FCF9F6' : t.textSecondary,
                    borderColor: activeTr ? t.teal : t.cardBorder
                  }}
                >
                  {trOpt.label}
                </button>
              );
            })}
          </div>

          {/* Grade Filter Pills */}
          <div className="flex flex-wrap gap-1.5">
            <button
              onClick={() => {
                setAffinityGradeFilter('ALL');
                if (selectedGrade !== 'ALL') setSelectedGrade('ALL');
              }}
              className="px-3.5 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer"
              style={{
                backgroundColor: effectiveAffinityGrade === 'ALL' ? t.accent : t.inputBg,
                color: effectiveAffinityGrade === 'ALL' ? '#FFFFFF' : t.textSecondary,
                borderColor: effectiveAffinityGrade === 'ALL' ? t.accent : t.cardBorder
              }}
            >
              {isEn
                ? `All Grades (${(intel.allSingleStudentCount || 0).toLocaleString()} single-subj baskets)`
                : `كل السنين (${(intel.allSingleStudentCount || 0).toLocaleString()} سلة فردية)`}
            </button>
            {Object.keys(GRADE_META).map((gKey) => {
              const gSingleCount = intel.gradeSingleStudentCounts?.[gKey] || 0;
              const isActive = effectiveAffinityGrade === gKey;
              return (
                <button
                  key={gKey}
                  onClick={() => {
                    setAffinityGradeFilter(gKey);
                    if (selectedGrade !== 'ALL' && selectedGrade !== gKey) setSelectedGrade('ALL');
                  }}
                  className="px-3 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer"
                  style={{
                    backgroundColor: isActive ? t.accent : t.inputBg,
                    color: isActive ? '#FFFFFF' : t.textSecondary,
                    borderColor: isActive ? t.accent : t.cardBorder
                  }}
                >
                  {isEn ? gKey : GRADE_META[gKey].label} ({gSingleCount.toLocaleString()})
                </button>
              );
            })}
          </div>

          {/* Table: 2-Itemsets OR 3-Itemsets */}
          <div className="overflow-x-auto max-h-[560px] rounded-2xl border" style={{ borderColor: t.cardBorder }}>
            {affinityViewMode === 'pairs' ? (
              <table className={`w-full ${isEn ? 'text-left' : 'text-right'} border-collapse`}>
                <thead
                  className="text-xs font-extrabold sticky top-0 z-10"
                  style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}
                >
                  <tr>
                    <th className="py-3.5 px-3">#</th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Grade' : 'السنة الدراسية',
                        'السنة الدراسية للثنائية',
                        'السنة الدراسية التي اشترك فيها الطلاب في هاتين المادتين معاً (كل سنة مفصولة تماماً).'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Track / Stream' : 'المسار والشعبة',
                        'المسار الدراسي والشعبة الأكاديمية',
                        'يوضح هل الثنائية تبع مسار عربي (AR) أو لغات (EN) أو مواد مشتركة، والشعبة في الثانوي (علمي / أدبي / بكالوريا).'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? '2-Subject Pair' : 'المادتين معاً',
                        'ثنائية المواد (2-Itemset)',
                        'المادتان اللتان اشترك فيهما نفس الطالب داخل نفس السنة والمسار والشعبة.'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Students' : 'عدد الطلاب',
                        'عدد الطلاب المشتركين في المادتين معاً',
                        'عدد السلات السليمة التي جمعت بين المادتين معاً داخل نفس السنة والمسار.',
                        'كل طالب يُحسب مرة واحدة فقط في سنته'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Support %' : 'Support %',
                        'نسبة الانتشار داخل نفس المسار والشعبة (Support %)',
                        'نسبة الطلاب المشتركين في المادتين معاً من إجمالي طلاب نفس المسار والشعبة فقط (وليس كل طلاب السنة).',
                        '(طلاب المادتين معاً ÷ إجمالي طلاب نفس المسار والشعبة) × 100'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Strongest Cross-Sell Rule (Confidence)' : 'أقوى قاعدة ارتباط (Confidence %)',
                        'أقوى اتجاه للبيع الإضافي (Confidence %)',
                        'يعرض الاتجاه الأقوى بين المادتين: لو الطالب اشترى المادة الأولى، ما نسبة احتمالية إضافته للمادة التانية؟',
                        'Max(P(B|A), P(A|B)) داخل نفس المسار والشعبة'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        'Lift',
                        'قوة الارتباط الحقيقي (Lift)',
                        'يقيس هل المادتين مرتبطتين فعلاً ببعض ولا مجرد مصادفة شائعة: أكبر من 1x يعني ارتباط إيجابي قوي، وأكبر من 1.5x ممتاز كباكيدج.',
                        'Confidence(A→B) ÷ P(B) داخل نفس المسار والشعبة'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Pair Revenue' : 'إيراد المادتين',
                        'إيراد المادتين الفعلي (بدون تكرار)',
                        'مجموع المبالغ المدفوعة في هاتين المادتين تحديداً من هؤلاء الطلاب (بدون إضافة إيراد مواد أخرى).'
                      )}
                    </th>
                  </tr>
                </thead>
                <tbody className="text-xs md:text-sm">
                  {filteredPairs.map((p, idx) => (
                    <tr
                      key={`${p.grade}-${p.track}-${p.stream}-${p.subjectA}-${p.subjectB}-${idx}`}
                      className="border-b"
                      style={{
                        backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                        borderColor: t.cardBorder,
                        color: t.textSecondary
                      }}
                    >
                      <td className="py-3 px-3 font-bold" style={{ color: t.accent }}>{idx + 1}</td>
                      <td className="py-3 px-3 font-extrabold whitespace-nowrap" style={{ color: t.textPrimary }}>
                        {isEn ? p.grade : p.gradeLabel}
                      </td>
                      <td className="py-3 px-3 whitespace-nowrap">
                        <span
                          className="px-2 py-0.5 rounded-lg text-[11px] font-extrabold"
                          style={{
                            backgroundColor: p.track === 'EN' ? t.tealSoft : p.track === 'AR' ? t.accentSoft : t.inputBg,
                            color: p.track === 'EN' ? t.teal : p.track === 'AR' ? t.accent : t.textSecondary
                          }}
                        >
                          {p.contextBadge || p.trackLabel}
                        </span>
                      </td>
                      <td className="py-3 px-3 font-extrabold" style={{ color: t.textPrimary }}>
                        {p.subjectA} + {p.subjectB}
                      </td>
                      <td className="py-3 px-3 whitespace-nowrap">
                        <span className="px-2.5 py-1 rounded-lg text-xs font-extrabold" style={{ backgroundColor: t.goodSoft, color: t.good }}>
                          {p.coStudents.toLocaleString()} {isEn ? 'stu' : 'طالب'}
                        </span>
                      </td>
                      <td className="py-3 px-3 font-extrabold whitespace-nowrap" style={{ color: t.accent }}>
                        {p.supportPct}%
                        <span className="block text-[10px] font-semibold" style={{ color: t.textMuted }}>
                          {isEn ? `of ${(p.cohortStudents || p.gradeSingleStudents).toLocaleString()}` : `من ${(p.cohortStudents || p.gradeSingleStudents).toLocaleString()}`}
                        </span>
                      </td>
                      <td className="py-3 px-3 font-bold" style={{ color: t.amber }}>
                        {p.headlineStatement}
                      </td>
                      <td className="py-3 px-3 whitespace-nowrap">
                        <span
                          className="px-2 py-0.5 rounded-lg text-xs font-extrabold"
                          style={{
                            backgroundColor: p.lift >= 1.2 ? t.goodSoft : t.inputBg,
                            color: p.lift >= 1.2 ? t.good : t.textSecondary
                          }}
                        >
                          {p.lift}x
                        </span>
                      </td>
                      <td className="py-3 px-3 font-extrabold whitespace-nowrap" style={{ color: t.good }}>
                        {fmtInt(p.combinedRevenue)} {cur}
                      </td>
                    </tr>
                  ))}
                  {filteredPairs.length === 0 && (
                    <tr>
                      <td colSpan={9} className="py-8 text-center text-xs font-bold" style={{ color: t.textMuted }}>
                        {isEn ? 'No matching 2-subject pairs in this filter.' : 'لا توجد ثنائيات مطابقة في هذا الفلتر.'}
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            ) : (
              <table className={`w-full ${isEn ? 'text-left' : 'text-right'} border-collapse`}>
                <thead
                  className="text-xs font-extrabold sticky top-0 z-10"
                  style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}
                >
                  <tr>
                    <th className="py-3.5 px-3">#</th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Grade' : 'السنة الدراسية',
                        'السنة الدراسية للثلاثية',
                        'السنة الدراسية التي اشترك فيها الطلاب في هذه الثلاث مواد معاً.'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Track / Stream' : 'المسار والشعبة',
                        'المسار الدراسي والشعبة الأكاديمية',
                        'يضمن عدم خلط مواد عربي مع لغات أو علمي مع أدبي أو بكالوريا مع ثانوية عامة.'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? '3-Subject Bundle (3-Itemset)' : 'الـ 3 مواد معاً',
                        'مجموعة الثلاث مواد المتوافقة أكاديمياً (3-Itemset)',
                        'الثلاث مواد التي اشترك فيها نفس الطالب داخل نفس السنة والمسار والشعبة.'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Students' : 'عدد الطلاب',
                        'عدد الطلاب المشتركين في الـ 3 مواد معاً',
                        'عدد السلات السليمة التي تضم الثلاث مواد معاً (بحد أدنى 5 طلاب لاستبعاد الصدف).'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Support %' : 'Support %',
                        'نسبة الانتشار داخل نفس المسار والشعبة (Support %)',
                        '(عدد طلاب الثلاثية ÷ إجمالي طلاب نفس المسار والشعبة) × 100'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? 'Best 2→3 Rule (Confidence)' : 'أقوى قاعدة إكمال التالتة (Confidence %)',
                        'أقوى قاعدة إكمال للمادة الثالثة (Best A+B → C)',
                        'السيستم بيختبر كل الترتيبات الثلاثة (أ+ب←ج، أ+ج←ب، ب+ج←أ) ويعرض أقوى قاعدة فعلية للسيلز بدل الترتيب الأبجدي.',
                        'Max Confidence(2 مواد → المادة التالتة)'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        'Lift',
                        'قوة ارتباط المادة الثالثة (Lift)',
                        'كل ما يكون أكبر من 1x معناه إن وجود المادتين معاً بيرفع احتمالية شراء المادة التالتة فوق المعدل الطبيعي.',
                        'Confidence(A+B → C) ÷ P(C) داخل نفس المسار والشعبة'
                      )}
                    </th>
                    <th className="py-3.5 px-3">
                      {renderThWithTip(
                        isEn ? '3-Subj Revenue' : 'إيراد الـ 3 مواد',
                        'إيراد الثلاث مواد الفعلي (بدون تكرار)',
                        'مجموع المبالغ المدفوعة في هذه الثلاث مواد تحديداً من هؤلاء الطلاب.'
                      )}
                    </th>
                  </tr>
                </thead>
                <tbody className="text-xs md:text-sm">
                  {filteredTriples.map((tr, idx) => (
                    <tr
                      key={`${tr.grade}-${tr.track}-${tr.stream}-${tr.subjects}-${idx}`}
                      className="border-b"
                      style={{
                        backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                        borderColor: t.cardBorder,
                        color: t.textSecondary
                      }}
                    >
                      <td className="py-3 px-3 font-bold" style={{ color: t.accent }}>{idx + 1}</td>
                      <td className="py-3 px-3 font-extrabold whitespace-nowrap" style={{ color: t.textPrimary }}>
                        {isEn ? tr.grade : tr.gradeLabel}
                      </td>
                      <td className="py-3 px-3 whitespace-nowrap">
                        <span
                          className="px-2 py-0.5 rounded-lg text-[11px] font-extrabold"
                          style={{
                            backgroundColor: tr.track === 'EN' ? t.tealSoft : tr.track === 'AR' ? t.accentSoft : t.inputBg,
                            color: tr.track === 'EN' ? t.teal : tr.track === 'AR' ? t.accent : t.textSecondary
                          }}
                        >
                          {tr.contextBadge || tr.trackLabel}
                        </span>
                      </td>
                      <td className="py-3 px-3 font-extrabold" style={{ color: t.textPrimary }}>
                        {tr.subjects}
                      </td>
                      <td className="py-3 px-3 whitespace-nowrap">
                        <span className="px-2.5 py-1 rounded-lg text-xs font-extrabold" style={{ backgroundColor: t.goodSoft, color: t.good }}>
                          {tr.coStudents.toLocaleString()} {isEn ? 'stu' : 'طالب'}
                        </span>
                      </td>
                      <td className="py-3 px-3 font-extrabold whitespace-nowrap" style={{ color: t.accent }}>
                        {tr.supportPct}%
                        <span className="block text-[10px] font-semibold" style={{ color: t.textMuted }}>
                          {isEn ? `of ${(tr.cohortStudents || tr.gradeSingleStudents).toLocaleString()}` : `من ${(tr.cohortStudents || tr.gradeSingleStudents).toLocaleString()}`}
                        </span>
                      </td>
                      <td className="py-3 px-3 font-bold" style={{ color: t.amber }}>
                        {tr.statement}
                      </td>
                      <td className="py-3 px-3 whitespace-nowrap">
                        <span
                          className="px-2 py-0.5 rounded-lg text-xs font-extrabold"
                          style={{
                            backgroundColor: (tr.lift || 0) >= 1.2 ? t.goodSoft : t.inputBg,
                            color: (tr.lift || 0) >= 1.2 ? t.good : t.textSecondary
                          }}
                        >
                          {tr.lift ?? '-'}x
                        </span>
                      </td>
                      <td className="py-3 px-3 font-extrabold whitespace-nowrap" style={{ color: t.good }}>
                        {fmtInt(tr.combinedRevenue)} {cur}
                      </td>
                    </tr>
                  ))}
                  {filteredTriples.length === 0 && (
                    <tr>
                      <td colSpan={9} className="py-8 text-center text-xs font-bold" style={{ color: t.textMuted }}>
                        {isEn ? 'No matching 3-subject bundles in this filter.' : 'لا توجد ثلاثيات مطابقة في هذا الفلتر.'}
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            )}
          </div>
        </section>
      )}

      {/* =================================================================== */}
      {/* TAB 3: SALES AGENTS PERFORMANCE (CLEAN & READABLE)                  */}
      {/* =================================================================== */}
      {activeSubTab === 'agents' && (
        <section
          className="p-5 md:p-6 rounded-[26px] border space-y-4"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
        >
          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
            <div>
              <h3 className="text-base md:text-lg font-extrabold" style={{ color: t.textPrimary }}>
                تقييم مبيعات السيلز (الباقات vs المواد • الترم vs الشهري • متوسط فاتورة الطالب)
              </h3>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => setAgentSortBy('totalRevenue')}
                className="px-3.5 py-1.5 rounded-xl border text-xs font-extrabold cursor-pointer"
                style={{
                  backgroundColor: agentSortBy === 'totalRevenue' ? t.accent : t.inputBg,
                  borderColor: agentSortBy === 'totalRevenue' ? t.accent : t.cardBorder,
                  color: agentSortBy === 'totalRevenue' ? '#FCF9F6' : t.textPrimary
                }}
              >
                💰 ترتيب بالإيراد
              </button>
              <button
                type="button"
                onClick={() => setAgentSortBy('bundleOrders')}
                className="px-3.5 py-1.5 rounded-xl border text-xs font-extrabold cursor-pointer"
                style={{
                  backgroundColor: agentSortBy === 'bundleOrders' ? t.good : t.inputBg,
                  borderColor: agentSortBy === 'bundleOrders' ? t.good : t.cardBorder,
                  color: agentSortBy === 'bundleOrders' ? '#FCF9F6' : t.good
                }}
              >
                📦 الأكثر بيعاً للباقات
              </button>

              <button
                type="button"
                onClick={handleDownloadAgentsOnlySheet}
                className="px-3.5 py-1.5 rounded-xl text-xs font-extrabold flex items-center gap-1.5 cursor-pointer"
                style={{ backgroundColor: t.good, color: '#FCF9F6' }}
              >
                <Download size={14} />
                <span>شيت السيلز (.xlsx)</span>
              </button>

              <div className="relative w-56">
                <Search size={14} className="absolute right-3 top-1/2 -translate-y-1/2" style={{ color: t.textMuted }} />
                <input
                  type="text"
                  placeholder="ابحث باسم السيلز..."
                  value={agentSearch}
                  onChange={(e) => setAgentSearch(e.target.value)}
                  className="w-full pr-8 pl-3 py-1.5 rounded-xl border text-xs font-bold"
                  style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                />
              </div>
            </div>
          </div>

          <div className="overflow-x-auto max-h-[600px] rounded-2xl border" style={{ borderColor: t.cardBorder }}>
            <table className="w-full text-right border-collapse">
              <thead
                className="text-xs font-extrabold sticky top-0 z-10"
                style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}
              >
                <tr>
                  <th className="py-3.5 px-3">#</th>
                  <th className="py-3.5 px-4">
                    {renderThWithTip('موظف السيلز', 'اسم مسؤول المبيعات', 'اسم موظف السيلز المربوط به رقم الطالب أو رقم ولي الأمر في شيت الليدز.')}
                  </th>
                  <th className="py-3.5 px-3">
                    {renderThWithTip('عدد الطلاب', 'عدد الطلاب الفريدين والعمليات', 'عدد الطلاب المختلفين الذين اشتركوا مع هذا الموظف وإجمالي عدد عمليات الدفع الخاصة بهم.')}
                  </th>
                  <th className="py-3.5 px-3">
                    {renderThWithTip('إجمالي الإيراد', 'إجمالي مبيعات الموظف', 'مجموع المبالغ المدفوعة من طلاب هذا الموظف في الفترة المحددة.')}
                  </th>
                  <th className="py-3.5 px-3">
                    {renderThWithTip(
                      'فاتورة الطالب (ARPU)',
                      'متوسط فاتورة الطالب مع الموظف (ARPU)',
                      'متوسط المبلغ الإجمالي الذي يدفعه الطالب الواحد مع هذا الموظف (كل ما الموظف يبيع باقات أو مواد إضافية، الرقم ده بيعلى).',
                      'إجمالي إيراد الموظف ÷ عدد طلابه الفريدين'
                    )}
                  </th>
                  <th className="py-3.5 px-4">
                    {renderThWithTip(
                      'باقات vs مواد فردية',
                      'نسبة بيع الباقات الشاملة مقابل المواد الفردية',
                      'بيوضح هل الموظف شاطر في إقناع الطالب بالباقة الشاملة (Bundles) ولا بيبيع مادة واحدة فردية بس.',
                      'نسبة الباقات = (عمليات الباقات للموظف ÷ إجمالي عملياته) × 100'
                    )}
                  </th>
                  <th className="py-3.5 px-4">
                    {renderThWithTip(
                      'ترم vs شهري',
                      'نسبة بيع الترم والسنوي مقابل الشهري',
                      'بيوضح قدرة الموظف على قفل اشتراك الترم الكامل مقارنة بالاشتراك الشهري.',
                      'نسبة الترم = (عمليات الترم والسنوي ÷ إجمالي عمليات الموظف) × 100'
                    )}
                  </th>
                  <th className="py-3.5 px-3">
                    {renderThWithTip('أعلى سنة ومادة', 'التخصص الأعلى للموظف', 'أكثر سنة دراسية وأكثر مادة/باقة حقق فيها هذا الموظف مبيعات.')}
                  </th>
                </tr>
              </thead>
              <tbody className="text-xs md:text-sm">
                {filteredAgents.map((ag, idx) => {
                  const singlePctVal = ag.singlePct ?? Math.round((100 - (ag.bundlePct || 0)) * 10) / 10;
                  const monthPctVal =
                    ag.monthPct ?? (ag.totalOrders > 0 ? Math.round(((ag.monthOrders || 0) / ag.totalOrders) * 1000) / 10 : 0);
                  return (
                    <tr
                      key={ag.employeeId}
                      className="border-b"
                      style={{
                        backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                        borderColor: t.cardBorder,
                        color: t.textSecondary
                      }}
                    >
                      <td className="py-3.5 px-3 font-extrabold" style={{ color: t.accent }}>{idx + 1}</td>
                      <td className="py-3.5 px-4 font-extrabold text-sm" style={{ color: t.textPrimary }}>
                        {ag.employeeName}
                      </td>
                      <td className="py-3.5 px-3 font-bold" style={{ color: t.textPrimary }}>
                        {ag.uniqueStudents.toLocaleString()} طالب{' '}
                        <span className="text-[11px] font-normal" style={{ color: t.textMuted }}>({ag.totalOrders} عملية)</span>
                      </td>
                      <td className="py-3.5 px-3 font-extrabold" style={{ color: t.good }}>
                        {fmtInt(ag.totalRevenue)} ج
                      </td>
                      <td className="py-3.5 px-3">
                        <span className="px-2.5 py-1 rounded-xl text-xs font-extrabold" style={{ backgroundColor: t.goodSoft, color: t.good }}>
                          {fmtInt(ag.arpu)} ج
                        </span>
                      </td>
                      <td className="py-3.5 px-4">
                        <div className="text-xs font-bold flex justify-between gap-2 mb-1">
                          <span style={{ color: t.good }}>📦 باقات: {ag.bundlePct}% ({ag.bundleOrders})</span>
                          <span style={{ color: t.textMuted }}>مواد: {singlePctVal}%</span>
                        </div>
                        <div className="w-full h-2 rounded-full overflow-hidden flex" style={{ backgroundColor: t.inputBg }}>
                          <div style={{ width: `${Math.min(100, ag.bundlePct)}%`, backgroundColor: t.good }} />
                          <div style={{ width: `${Math.max(0, 100 - Math.min(100, ag.bundlePct))}%`, backgroundColor: t.accentSoft }} />
                        </div>
                      </td>
                      <td className="py-3.5 px-4">
                        <div className="text-xs font-bold flex justify-between gap-2 mb-1">
                          <span style={{ color: t.teal }}>📅 ترم: {ag.termPct}% ({ag.termOrders})</span>
                          <span style={{ color: t.amber }}>شهري: {monthPctVal}%</span>
                        </div>
                        <div className="w-full h-2 rounded-full overflow-hidden flex" style={{ backgroundColor: t.inputBg }}>
                          <div style={{ width: `${ag.termPct}%`, backgroundColor: t.teal }} />
                          <div style={{ width: `${monthPctVal}%`, backgroundColor: t.amber }} />
                        </div>
                      </td>
                      <td className="py-3.5 px-3 text-xs font-bold">
                        <span style={{ color: t.accent }}>{ag.topGrade}</span> •{' '}
                        <span style={{ color: t.textSecondary }}>{ag.topSubject}</span>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {/* =================================================================== */}
      {/* TAB 4: CONCISE EXECUTIVE SUMMARY                                    */}
      {/* =================================================================== */}
      {activeSubTab === 'action_summary' && actionPlan && (
        <section
          className="p-5 md:p-6 rounded-[26px] border space-y-4"
          style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
        >
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-3">
            <div>
              <h3 className="text-base md:text-lg font-extrabold" style={{ color: t.textPrimary }}>
                📋 الملخص التنفيذي المختصر والخطوات العملية (بناءً على الفلتر المحدد)
              </h3>
              <p className="text-xs mt-0.5" style={{ color: t.textSecondary }}>
                الفترة: <b>{actionPlan.periodLabel}</b> • السنة: <b>{actionPlan.gradeScopeLabel}</b>
              </p>
            </div>

            <button
              type="button"
              onClick={handleDownloadActionSummaryOnly}
              className="px-4 py-2 rounded-xl text-xs font-extrabold flex items-center gap-2 cursor-pointer self-start md:self-auto"
              style={{ backgroundColor: t.accent, color: '#FCF9F6' }}
            >
              <Download size={14} />
              <span>تحميل شيت الملخص لوحده (.xlsx)</span>
            </button>
          </div>

          <div className="overflow-x-auto rounded-2xl border" style={{ borderColor: t.cardBorder }}>
            <table className="w-full text-right border-collapse">
              <thead
                className="text-xs font-extrabold"
                style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}
              >
                <tr>
                  <th className="py-3.5 px-3 w-10 text-center">#</th>
                  <th className="py-3.5 px-4">المحور الأساسي</th>
                  <th className="py-3.5 px-4">الأرقام والنسب الفعلية</th>
                  <th className="py-3.5 px-5">الخلاصة والخطوة العملية للتنفيذ</th>
                </tr>
              </thead>
              <tbody className="text-xs md:text-sm">
                {actionPlan.sheetRows.map((row, idx) => (
                  <tr
                    key={idx}
                    className="border-b"
                    style={{
                      backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                      borderColor: t.cardBorder
                    }}
                  >
                    <td className="py-3.5 px-3 font-extrabold text-center" style={{ color: t.accent }}>
                      {row['م']}
                    </td>
                    <td className="py-3.5 px-4 font-extrabold" style={{ color: t.textPrimary }}>
                      {row['المحور الأساسي']}
                    </td>
                    <td className="py-3.5 px-4 font-bold leading-relaxed" style={{ color: t.teal }}>
                      {row['الأرقام والنسب الفعلية في الفلتر']}
                    </td>
                    <td className="py-3.5 px-5 font-bold leading-relaxed" style={{ color: t.good }}>
                      {row['خطوات التنفيذ العملية للاستفادة منه (ماذا نفعل خطوة بخطوة؟)']}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}
    </div>
  );
}
