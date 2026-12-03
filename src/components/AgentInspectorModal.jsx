import React, { useState, useMemo } from 'react';
import { Eye, Download, X, Search, Package, Users, CreditCard, Phone } from 'lucide-react';

export default function AgentInspectorModal({
  inspectedAgent,
  t,
  startDate,
  endDate,
  initialStudentTypeFilter = 'all',
  onClose,
  onExportExcel
}) {
  const [tab, setTab] = useState('students'); // 'students' | 'subscriptions' | 'phones'
  const [studentTypeFilter, setStudentTypeFilter] = useState(initialStudentTypeFilter);
  const [sourceFilter, setSourceFilter] = useState('all');
  const [phoneFilter, setPhoneFilter] = useState('all');
  const [search, setSearch] = useState('');
  const [phoneLimit, setPhoneLimit] = useState(250);

  const filteredSubs = useMemo(() => {
    if (!inspectedAgent) return [];
    const q = search.trim().toLowerCase();
    return (inspectedAgent.allOrders || []).filter((o) => {
      if (studentTypeFilter !== 'all' && o.studentType !== studentTypeFilter) return false;
      if (sourceFilter === 'Fawry' && (o.source !== 'Fawry' || o.isParentMatch || o.isPaymentCodeMatch)) return false;
      if (sourceFilter === 'Vodafone' && (o.source !== 'Vodafone' || o.isParentMatch || o.isPaymentCodeMatch)) return false;
      if (sourceFilter === 'payment_code' && !o.isPaymentCodeMatch) return false;
      if (sourceFilter === 'parent' && !o.isParentMatch) return false;
      if (!q) return true;
      return (
        (o.phone && o.phone.toLowerCase().includes(q)) ||
        (o.parentPhone && o.parentPhone.toLowerCase().includes(q)) ||
        (o.studentName && o.studentName.toLowerCase().includes(q)) ||
        (o.subject && o.subject.toLowerCase().includes(q)) ||
        (o.source && o.source.toLowerCase().includes(q))
      );
    });
  }, [inspectedAgent, studentTypeFilter, sourceFilter, search]);

  const filteredStudents = useMemo(() => {
    if (!inspectedAgent) return [];
    const q = search.trim().toLowerCase();
    return (inspectedAgent.studentsList || []).filter((s) => {
      if (studentTypeFilter !== 'all' && s.studentType !== studentTypeFilter) return false;
      if (!q) return true;
      return (
        (s.studentPhone && s.studentPhone.toLowerCase().includes(q)) ||
        (s.parentPhone && s.parentPhone.toLowerCase().includes(q)) ||
        (s.grades && s.grades.toLowerCase().includes(q)) ||
        (s.subjects && s.subjects.toLowerCase().includes(q)) ||
        (s.leadSource && s.leadSource.toLowerCase().includes(q))
      );
    });
  }, [inspectedAgent, studentTypeFilter, search]);

  const filteredPhones = useMemo(() => {
    if (!inspectedAgent) return [];
    const q = search.trim().toLowerCase();
    return (inspectedAgent.leadPhones || []).filter((p) => {
      if (phoneFilter === 'subscribed' && !p.isSubscribed) return false;
      if (phoneFilter === 'unsubscribed' && p.isSubscribed) return false;
      if (!q) return true;
      return (
        (p.phone && p.phone.toLowerCase().includes(q)) ||
        (p.sources && p.sources.toLowerCase().includes(q))
      );
    });
  }, [inspectedAgent, phoneFilter, search]);

  if (!inspectedAgent) return null;

  const grandRev = Math.round(inspectedAgent.grandTotalRev ?? inspectedAgent.directTotalRev ?? 0);
  const grandPoints = Math.round((grandRev / 250) * 10) / 10;

  return (
    <div
      onClick={onClose}
      className="fixed inset-0 z-50 flex items-center justify-center p-3 md:p-6 bg-black/55 backdrop-blur-xs"
      dir="rtl"
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-6xl max-h-[92vh] rounded-3xl border flex flex-col overflow-hidden shadow-2xl"
        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
      >
        {/* Header */}
        <div
          className="px-5 py-4 border-b flex flex-wrap items-center justify-between gap-3"
          style={{ backgroundColor: t.appliedBg, borderColor: t.cardBorder }}
        >
          <div className="flex items-center gap-3 min-w-0">
            <div
              className="w-11 h-11 rounded-2xl flex items-center justify-center shrink-0"
              style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
            >
              <Eye size={22} />
            </div>
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="text-lg md:text-xl font-black truncate" style={{ color: t.textPrimary }}>
                  {inspectedAgent.employeeName}
                </h2>
                <span
                  className="px-2.5 py-0.5 rounded-full text-[11px] font-extrabold border"
                  style={{
                    backgroundColor:
                      inspectedAgent.profileType === 'new'
                        ? t.goodSoft
                        : inspectedAgent.profileType === 'renewal'
                        ? t.tealSoft
                        : t.amberSoft,
                    borderColor:
                      inspectedAgent.profileType === 'new'
                        ? t.good
                        : inspectedAgent.profileType === 'renewal'
                        ? t.teal
                        : t.amber,
                    color:
                      inspectedAgent.profileType === 'new'
                        ? t.good
                        : inspectedAgent.profileType === 'renewal'
                        ? t.teal
                        : t.amber
                  }}
                >
                  {inspectedAgent.profileBadge}
                </span>
                <span
                  className="px-2.5 py-0.5 rounded-full text-[11px] font-bold"
                  style={{ backgroundColor: t.cardBg, color: t.textMuted }}
                >
                  {startDate || endDate ? `${startDate || 'البداية'} ← ${endDate || 'النهاية'}` : 'كل الفترات'}
                </span>
              </div>
              <p className="text-xs font-semibold mt-0.5" style={{ color: t.textSecondary }}>
                {inspectedAgent.profileSummaryAr}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              onClick={onExportExcel}
              className="px-3.5 py-2 rounded-xl text-xs font-extrabold flex items-center gap-1.5 cursor-pointer transition-opacity hover:opacity-90"
              style={{ backgroundColor: t.good, color: '#FDFBF7' }}
            >
              <Download size={14} />
              <span>تصدير Excel</span>
            </button>
            <button
              onClick={onClose}
              className="p-2 rounded-xl border cursor-pointer transition-colors"
              style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
              title="إغلاق"
            >
              <X size={18} />
            </button>
          </div>
        </div>

        {/* Scrollable Content */}
        <div className="flex-1 overflow-y-auto">
          {/* 5 Clean Summary Metrics */}
          <div
            className="px-5 py-3.5 border-b grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3"
            style={{ backgroundColor: t.pageBg, borderColor: t.cardBorder }}
          >
            <div className="p-3 rounded-2xl border" style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}>
              <div className="text-[11px] font-bold" style={{ color: t.textMuted }}>
                إجمالي التارجت والنقاط
              </div>
              <div className="text-lg font-black tabular-nums mt-0.5" style={{ color: t.good }}>
                {grandRev.toLocaleString()} ج
              </div>
              <div className="text-[11px] font-bold tabular-nums" style={{ color: t.textSecondary }}>
                {inspectedAgent.allOrders.length.toLocaleString()} اشتراك • {grandPoints} نقطة
              </div>
            </div>

            <div className="p-3 rounded-2xl border" style={{ backgroundColor: t.cardBg, borderColor: t.good }}>
              <div className="text-[11px] font-bold" style={{ color: t.good }}>
                🟢 طلاب جدد (New)
              </div>
              <div className="text-lg font-black tabular-nums mt-0.5" style={{ color: t.good }}>
                {(inspectedAgent.newStudentsCount || 0).toLocaleString()}{' '}
                <span className="text-xs font-bold">({inspectedAgent.newPct || 0}%)</span>
              </div>
              <div className="text-[11px] font-bold tabular-nums" style={{ color: t.textSecondary }}>
                {Math.round(inspectedAgent.newRev || 0).toLocaleString()} ج • {inspectedAgent.newOrdersCount || 0} أوردر
              </div>
            </div>

            <div className="p-3 rounded-2xl border" style={{ backgroundColor: t.cardBg, borderColor: t.teal }}>
              <div className="text-[11px] font-bold" style={{ color: t.teal }}>
                🔵 تجديد (Renewal)
              </div>
              <div className="text-lg font-black tabular-nums mt-0.5" style={{ color: t.teal }}>
                {(inspectedAgent.renewalStudentsCount || 0).toLocaleString()}{' '}
                <span className="text-xs font-bold">({inspectedAgent.renewalPct || 0}%)</span>
              </div>
              <div className="text-[11px] font-bold tabular-nums" style={{ color: t.textSecondary }}>
                {Math.round(inspectedAgent.renewalRev || 0).toLocaleString()} ج • {inspectedAgent.renewalOrdersCount || 0} أوردر
              </div>
            </div>

            <div className="p-3 rounded-2xl border" style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}>
              <div className="text-[11px] font-bold" style={{ color: t.amber }}>
                القنوات وطريقة الربط
              </div>
              <div className="text-sm font-black tabular-nums mt-1" style={{ color: t.textPrimary }}>
                فوري: {inspectedAgent.directFawryCount} • فودافون: {inspectedAgent.directVodaCount}
              </div>
              <div className="text-[11px] font-bold tabular-nums mt-0.5" style={{ color: t.accent }}>
                Pay: +{inspectedAgent.paymentCodeOrdersCount || 0} • Parent: +{inspectedAgent.parentOrdersCount || 0}
              </div>
            </div>

            <div className="p-3 rounded-2xl border col-span-2 sm:col-span-1" style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}>
              <div className="text-[11px] font-bold" style={{ color: t.textMuted }}>
                الليدز المسجلة
              </div>
              <div className="text-lg font-black tabular-nums mt-0.5" style={{ color: t.textPrimary }}>
                {inspectedAgent.totalLeads.toLocaleString()}
              </div>
              <div className="text-[11px] font-bold tabular-nums" style={{ color: t.good }}>
                مشتركين: {(inspectedAgent.totalUniqueStudents || 0).toLocaleString()} طالب
              </div>
            </div>
          </div>

          {/* Sales Behavior Snapshot (3 Clear Cards) */}
          <div
            className="px-5 py-4 border-b grid grid-cols-1 lg:grid-cols-3 gap-3.5"
            style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}
          >
            {/* Card 1: New vs Renewal Deep Comparison */}
            <div className="p-3.5 rounded-2xl border space-y-2.5" style={{ backgroundColor: t.altRowBg, borderColor: t.cardBorder }}>
              <div className="flex items-center justify-between">
                <span className="text-xs font-extrabold" style={{ color: t.textPrimary }}>
                  🎯 ميزان الـ New مقابل الـ Renewal
                </span>
                <span className="text-[11px] font-bold tabular-nums" style={{ color: t.textMuted }}>
                  ARPU: {(inspectedAgent.overallARPU || 0).toLocaleString()} ج
                </span>
              </div>
              <div className="w-full h-2.5 rounded-full overflow-hidden flex" style={{ backgroundColor: t.inputBg }}>
                <div style={{ width: `${inspectedAgent.newPct || 0}%`, backgroundColor: t.good }} />
                <div style={{ width: `${inspectedAgent.renewalPct || 0}%`, backgroundColor: t.teal }} />
              </div>
              <div className="grid grid-cols-2 gap-2 text-[11px]">
                <div className="p-2 rounded-xl border" style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}>
                  <div className="font-extrabold" style={{ color: t.good }}>
                    🟢 جديد: {inspectedAgent.newStudentsCount || 0} طالب
                  </div>
                  <div className="tabular-nums mt-0.5" style={{ color: t.textSecondary }}>
                    متوسط الطالب: {(inspectedAgent.newARPU || 0).toLocaleString()} ج
                  </div>
                </div>
                <div className="p-2 rounded-xl border" style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}>
                  <div className="font-extrabold" style={{ color: t.teal }}>
                    🔵 تجديد: {inspectedAgent.renewalStudentsCount || 0} طالب
                  </div>
                  <div className="tabular-nums mt-0.5" style={{ color: t.textSecondary }}>
                    متوسط الطالب: {(inspectedAgent.renewalARPU || 0).toLocaleString()} ج
                  </div>
                </div>
              </div>
            </div>

            {/* Card 2: Bundles vs Single & Top Grades */}
            <div className="p-3.5 rounded-2xl border space-y-2.5" style={{ backgroundColor: t.altRowBg, borderColor: t.cardBorder }}>
              <div className="flex items-center justify-between">
                <span className="text-xs font-extrabold flex items-center gap-1" style={{ color: t.textPrimary }}>
                  <Package size={14} style={{ color: t.accent }} />
                  <span>نوع البيع (باقات vs مواد)</span>
                </span>
                <span className="text-[11px] font-bold tabular-nums" style={{ color: t.textMuted }}>
                  AOV: {(inspectedAgent.overallAOV || 0).toLocaleString()} ج
                </span>
              </div>
              <div className="space-y-1">
                <div className="flex justify-between text-[11px] font-bold tabular-nums">
                  <span style={{ color: t.accent }}>
                    📦 باقات: {inspectedAgent.bundleOrdersCount || 0} ({inspectedAgent.bundlePct || 0}%)
                  </span>
                  <span style={{ color: t.textSecondary }}>📘 مواد: {inspectedAgent.singleOrdersCount || 0}</span>
                </div>
                <div className="w-full h-2 rounded-full overflow-hidden flex" style={{ backgroundColor: t.inputBg }}>
                  <div style={{ width: `${inspectedAgent.bundlePct || 0}%`, backgroundColor: t.accent }} />
                  <div style={{ width: `${100 - (inspectedAgent.bundlePct || 0)}%`, backgroundColor: t.amber }} />
                </div>
              </div>
              <div className="flex items-center justify-between text-[11px] font-bold tabular-nums">
                <span style={{ color: t.good }}>🗓️ ترم/سنوي: {inspectedAgent.termOrdersCount || 0} ({inspectedAgent.termPct || 0}%)</span>
                <span style={{ color: t.textMuted }}>📆 شهري: {inspectedAgent.monthlyOrdersCount || 0}</span>
              </div>
              {inspectedAgent.topGrades?.length > 0 && (
                <div className="flex flex-wrap items-center gap-1 pt-1 border-t" style={{ borderColor: t.cardBorder }}>
                  <span className="text-[10px] font-bold" style={{ color: t.textMuted }}>
                    الصفوف:
                  </span>
                  {inspectedAgent.topGrades.slice(0, 4).map((g) => (
                    <span
                      key={g.grade}
                      className="px-2 py-0.5 rounded-lg text-[10px] font-extrabold border"
                      style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
                    >
                      {g.grade} ({g.orders})
                    </span>
                  ))}
                </div>
              )}
            </div>

            {/* Card 3: Top Subjects & Lead Sources */}
            <div className="p-3.5 rounded-2xl border space-y-2" style={{ backgroundColor: t.altRowBg, borderColor: t.cardBorder }}>
              <div className="text-xs font-extrabold" style={{ color: t.textPrimary }}>
                ⭐ أكثر ما يبيعه السيلز
              </div>
              {inspectedAgent.topSubjects?.length > 0 ? (
                <div className="space-y-1">
                  {inspectedAgent.topSubjects.slice(0, 4).map((sub) => (
                    <div
                      key={sub.subject}
                      className="flex items-center justify-between text-[11px] px-2.5 py-1 rounded-lg"
                      style={{ backgroundColor: t.cardBg }}
                    >
                      <span className="font-bold truncate ml-2" style={{ color: t.textPrimary }}>
                        {sub.isBundle ? '📦' : '📘'} {sub.subject}
                      </span>
                      <span className="font-extrabold shrink-0 tabular-nums" style={{ color: t.good }}>
                        {sub.orders} ({Math.round(sub.rev).toLocaleString()} ج)
                      </span>
                    </div>
                  ))}
                </div>
              ) : (
                <div className="text-xs" style={{ color: t.textMuted }}>
                  لا توجد اشتراكات في هذه الفترة.
                </div>
              )}
              {inspectedAgent.topLeadSources?.length > 0 && (
                <div className="flex flex-wrap items-center gap-1 pt-1 border-t" style={{ borderColor: t.cardBorder }}>
                  <span className="text-[10px] font-bold" style={{ color: t.textMuted }}>
                    السورسات:
                  </span>
                  {inspectedAgent.topLeadSources.slice(0, 3).map((ls) => (
                    <span
                      key={ls.source}
                      className="px-2 py-0.5 rounded-lg text-[10px] font-bold"
                      style={{ backgroundColor: t.accentSoft, color: t.accent }}
                    >
                      {ls.source} ({ls.students})
                    </span>
                  ))}
                </div>
              )}
            </div>
          </div>

          {/* Tabs + Filters Bar */}
          <div className="px-5 py-3 border-b space-y-2.5" style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}>
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-1.5">
                {[
                  { id: 'students', label: `الطلاب (${(inspectedAgent.studentsList || []).length})`, icon: Users },
                  { id: 'subscriptions', label: `الاشتراكات (${inspectedAgent.allOrders.length})`, icon: CreditCard },
                  { id: 'phones', label: `أرقام الليدز (${inspectedAgent.leadPhones.length})`, icon: Phone }
                ].map((tb) => {
                  const Icon = tb.icon;
                  const active = tab === tb.id;
                  return (
                    <button
                      key={tb.id}
                      onClick={() => setTab(tb.id)}
                      className="px-3.5 py-2 rounded-xl text-xs font-extrabold border flex items-center gap-1.5 cursor-pointer transition-all"
                      style={{
                        backgroundColor: active ? t.accent : t.inputBg,
                        borderColor: active ? t.accent : t.cardBorder,
                        color: active ? '#FDFBF7' : t.textPrimary
                      }}
                    >
                      <Icon size={14} />
                      <span>{tb.label}</span>
                    </button>
                  );
                })}
              </div>

              <div className="relative w-full sm:w-64">
                <Search size={14} className="absolute right-3 top-1/2 -translate-y-1/2" style={{ color: t.textMuted }} />
                <input
                  type="text"
                  placeholder="بحث برقم أو صف أو مادة..."
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  className="w-full pr-9 pl-3 py-1.5 rounded-xl text-xs border focus:outline-none"
                  style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                />
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2">
              {(tab === 'students' || tab === 'subscriptions') && (
                <div className="flex flex-wrap items-center gap-1.5">
                  {[
                    {
                      id: 'all',
                      label: `الكل (${tab === 'students' ? (inspectedAgent.studentsList || []).length : inspectedAgent.allOrders.length})`,
                      bg: t.accent
                    },
                    {
                      id: 'new',
                      label: `🟢 New (${tab === 'students' ? inspectedAgent.newStudentsCount || 0 : inspectedAgent.newOrdersCount || 0})`,
                      bg: t.good
                    },
                    {
                      id: 'renewal',
                      label: `🔵 Renewal (${tab === 'students' ? inspectedAgent.renewalStudentsCount || 0 : inspectedAgent.renewalOrdersCount || 0})`,
                      bg: t.teal
                    }
                  ].map((opt) => {
                    const active = studentTypeFilter === opt.id;
                    return (
                      <button
                        key={opt.id}
                        onClick={() => setStudentTypeFilter(opt.id)}
                        className="px-3 py-1 rounded-xl text-xs font-extrabold border cursor-pointer transition-all"
                        style={{
                          backgroundColor: active ? opt.bg : t.inputBg,
                          borderColor: active ? opt.bg : t.cardBorder,
                          color: active ? '#FDFBF7' : t.textSecondary
                        }}
                      >
                        {opt.label}
                      </button>
                    );
                  })}
                </div>
              )}

              {tab === 'subscriptions' && (
                <div className="flex flex-wrap items-center gap-1.5">
                  {[
                    { id: 'all', label: 'كل القنوات' },
                    { id: 'Fawry', label: `فوري (${inspectedAgent.directFawryCount})` },
                    { id: 'Vodafone', label: `فودافون (${inspectedAgent.directVodaCount})` },
                    { id: 'payment_code', label: `PayPhone (${inspectedAgent.paymentCodeOrdersCount || 0})` },
                    { id: 'parent', label: `ولي أمر (${inspectedAgent.parentOrdersCount})` }
                  ].map((f) => (
                    <button
                      key={f.id}
                      onClick={() => setSourceFilter(f.id)}
                      className="px-2.5 py-1 rounded-xl text-[11px] font-bold border cursor-pointer"
                      style={{
                        backgroundColor: sourceFilter === f.id ? t.appliedBg : t.inputBg,
                        borderColor: sourceFilter === f.id ? t.accent : t.cardBorder,
                        color: sourceFilter === f.id ? t.accent : t.textSecondary
                      }}
                    >
                      {f.label}
                    </button>
                  ))}
                </div>
              )}

              {tab === 'phones' && (
                <div className="flex flex-wrap items-center gap-1.5">
                  {[
                    { id: 'all', label: `الكل (${inspectedAgent.leadPhones.length})` },
                    { id: 'subscribed', label: `✅ مشترك (${inspectedAgent.leadPhones.filter((p) => p.isSubscribed).length})` },
                    { id: 'unsubscribed', label: `⏳ غير مشترك (${inspectedAgent.leadPhones.filter((p) => !p.isSubscribed).length})` }
                  ].map((f) => (
                    <button
                      key={f.id}
                      onClick={() => setPhoneFilter(f.id)}
                      className="px-3 py-1 rounded-xl text-xs font-bold border cursor-pointer"
                      style={{
                        backgroundColor: phoneFilter === f.id ? t.appliedBg : t.inputBg,
                        borderColor: phoneFilter === f.id ? t.accent : t.cardBorder,
                        color: phoneFilter === f.id ? t.accent : t.textSecondary
                      }}
                    >
                      {f.label}
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>

          {/* Table Content */}
          <div className="p-5">
            {tab === 'students' && (
              filteredStudents.length === 0 ? (
                <div className="py-10 text-center text-sm font-bold" style={{ color: t.textMuted }}>
                  لا يوجد طلاب مطابقين للفلتر الحالي.
                </div>
              ) : (
                <div className="overflow-x-auto rounded-2xl border" style={{ borderColor: t.cardBorder }}>
                  <table className="w-full text-right border-collapse">
                    <thead className="text-xs" style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}>
                      <tr>
                        <th className="py-3 px-3 font-bold">#</th>
                        <th className="py-3 px-3 font-bold">النوع</th>
                        <th className="py-3 px-3 font-bold">رقم الطالب</th>
                        <th className="py-3 px-3 font-bold">أول دفع تاريخياً</th>
                        <th className="py-3 px-3 font-bold">الأوردرات</th>
                        <th className="py-3 px-3 font-bold">إجمالي المدفوع</th>
                        <th className="py-3 px-3 font-bold">الصف والمواد</th>
                        <th className="py-3 px-3 font-bold">القناة / السورس</th>
                      </tr>
                    </thead>
                    <tbody className="text-xs md:text-sm">
                      {filteredStudents.map((s, idx) => {
                        const isRen = s.studentType === 'renewal';
                        return (
                          <tr
                            key={`${s.studentPhone}_${idx}`}
                            className="border-b"
                            style={{
                              backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                              borderColor: t.cardBorder,
                              color: t.textSecondary
                            }}
                          >
                            <td className="py-2.5 px-3 font-bold tabular-nums" style={{ color: t.textMuted }}>{idx + 1}</td>
                            <td className="py-2.5 px-3">
                              <span
                                className="px-2.5 py-0.5 rounded-full text-xs font-extrabold whitespace-nowrap"
                                style={{
                                  backgroundColor: isRen ? t.tealSoft : t.goodSoft,
                                  color: isRen ? t.teal : t.good
                                }}
                              >
                                {isRen ? '🔵 تجديد' : '🟢 جديد'}
                              </span>
                            </td>
                            <td className="py-2.5 px-3 font-mono font-extrabold" style={{ color: t.textPrimary }} dir="ltr">
                              <div>{s.studentPhone}</div>
                              {s.parentPhone && s.parentPhone !== '-' && s.parentPhone !== s.studentPhone && (
                                <div className="text-[10px] font-normal" style={{ color: t.accent }}>
                                  Par: {s.parentPhone}
                                </div>
                              )}
                            </td>
                            <td className="py-2.5 px-3 font-mono text-xs tabular-nums">
                              <div>{s.firstEverDate}</div>
                              <div className="text-[10px]" style={{ color: t.textMuted }}>
                                إجمالي تاريخي: {s.totalOrdersAllTime}
                              </div>
                            </td>
                            <td className="py-2.5 px-3 font-extrabold tabular-nums" style={{ color: t.textPrimary }}>
                              {s.ordersCount}
                            </td>
                            <td className="py-2.5 px-3 font-extrabold tabular-nums whitespace-nowrap" style={{ color: t.good }}>
                              {Math.round(s.totalRevenue).toLocaleString()} ج
                            </td>
                            <td className="py-2.5 px-3">
                              <div className="font-bold text-xs" style={{ color: t.textPrimary }}>
                                {s.grades} {s.hasBundle ? '📦' : '📘'}
                              </div>
                              <div className="text-[11px] max-w-xs truncate" title={s.subjects}>
                                {s.subjects}
                              </div>
                            </td>
                            <td className="py-2.5 px-3 text-xs">
                              <div className="font-bold" style={{ color: t.accent }}>{s.channels}</div>
                              {s.leadSource && s.leadSource !== '-' && (
                                <div className="text-[10px]" style={{ color: t.textMuted }}>{s.leadSource}</div>
                              )}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )
            )}

            {tab === 'subscriptions' && (
              filteredSubs.length === 0 ? (
                <div className="py-10 text-center text-sm font-bold" style={{ color: t.textMuted }}>
                  لا توجد اشتراكات مطابقة للفلتر الحالي.
                </div>
              ) : (
                <div className="overflow-x-auto rounded-2xl border" style={{ borderColor: t.cardBorder }}>
                  <table className="w-full text-right border-collapse">
                    <thead className="text-xs" style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}>
                      <tr>
                        <th className="py-3 px-3 font-bold">#</th>
                        <th className="py-3 px-3 font-bold">النوع</th>
                        <th className="py-3 px-3 font-bold">القناة</th>
                        <th className="py-3 px-3 font-bold">الربط</th>
                        <th className="py-3 px-3 font-bold">رقم الطالب</th>
                        <th className="py-3 px-3 font-bold">الصف والباقة</th>
                        <th className="py-3 px-3 font-bold">المادة</th>
                        <th className="py-3 px-3 font-bold">المبلغ</th>
                        <th className="py-3 px-3 font-bold">التاريخ</th>
                      </tr>
                    </thead>
                    <tbody className="text-xs md:text-sm">
                      {filteredSubs.map((o, idx) => {
                        const isRen = o.studentType === 'renewal';
                        const isFawry = o.source === 'Fawry';
                        return (
                          <tr
                            key={o.uid || idx}
                            className="border-b"
                            style={{
                              backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                              borderColor: t.cardBorder,
                              color: t.textSecondary
                            }}
                          >
                            <td className="py-2.5 px-3 font-bold tabular-nums" style={{ color: t.textMuted }}>{idx + 1}</td>
                            <td className="py-2.5 px-3">
                              <span
                                className="px-2 py-0.5 rounded-full text-xs font-extrabold whitespace-nowrap"
                                style={{
                                  backgroundColor: isRen ? t.tealSoft : t.goodSoft,
                                  color: isRen ? t.teal : t.good
                                }}
                              >
                                {isRen ? '🔵 تجديد' : '🟢 جديد'}
                              </span>
                            </td>
                            <td className="py-2.5 px-3">
                              <span
                                className="px-2 py-0.5 rounded-full text-xs font-extrabold"
                                style={{
                                  backgroundColor: isFawry ? t.amberSoft : t.tealSoft,
                                  color: isFawry ? t.amber : t.teal
                                }}
                              >
                                {isFawry ? 'فوري' : 'فودافون'}
                              </span>
                            </td>
                            <td className="py-2.5 px-3 text-xs font-bold" style={{ color: o.isParentMatch ? t.accent : t.good }}>
                              {o.isParentMatch ? 'ولي أمر' : o.isPaymentCodeMatch ? 'رقم دفع' : 'مباشر'}
                            </td>
                            <td className="py-2.5 px-3 font-mono font-bold" style={{ color: t.textPrimary }} dir="ltr">
                              {o.phone}
                            </td>
                            <td className="py-2.5 px-3 font-semibold" style={{ color: t.textPrimary }}>{o.studentName}</td>
                            <td className="py-2.5 px-3">{o.subject}</td>
                            <td className="py-2.5 px-3 font-extrabold tabular-nums whitespace-nowrap" style={{ color: t.good }}>
                              {Math.round(o.amount).toLocaleString()} ج
                            </td>
                            <td className="py-2.5 px-3 font-mono text-xs whitespace-nowrap">
                              <div>{o.date}</div>
                              {o.firstEverDate && o.firstEverDate !== '-' && (
                                <div className="text-[10px]" style={{ color: isRen ? t.teal : t.textMuted }}>
                                  أول دفع: {o.firstEverDate}
                                </div>
                              )}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              )
            )}

            {tab === 'phones' && (
              filteredPhones.length === 0 ? (
                <div className="py-10 text-center text-sm font-bold" style={{ color: t.textMuted }}>
                  لا توجد أرقام مطابقة للفلتر الحالي.
                </div>
              ) : (
                <div className="space-y-3">
                  <div className="overflow-x-auto rounded-2xl border" style={{ borderColor: t.cardBorder }}>
                    <table className="w-full text-right border-collapse">
                      <thead className="text-xs" style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}>
                        <tr>
                          <th className="py-3 px-4 font-bold">#</th>
                          <th className="py-3 px-4 font-bold">رقم الهاتف المسجل</th>
                          <th className="py-3 px-4 font-bold">الحالة</th>
                          <th className="py-3 px-4 font-bold">القنوات</th>
                          <th className="py-3 px-4 font-bold">عدد الاشتراكات</th>
                          <th className="py-3 px-4 font-bold">إجمالي المدفوع</th>
                        </tr>
                      </thead>
                      <tbody className="text-xs md:text-sm">
                        {filteredPhones.slice(0, phoneLimit).map((p, idx) => (
                          <tr
                            key={p.phone || idx}
                            className="border-b"
                            style={{
                              backgroundColor: idx % 2 === 1 ? t.altRowBg : t.cardBg,
                              borderColor: t.cardBorder,
                              color: t.textSecondary
                            }}
                          >
                            <td className="py-2.5 px-4 font-bold tabular-nums" style={{ color: t.textMuted }}>{idx + 1}</td>
                            <td className="py-2.5 px-4 font-mono font-extrabold" style={{ color: t.textPrimary }} dir="ltr">
                              {p.phone}
                            </td>
                            <td className="py-2.5 px-4">
                              <div className="flex flex-wrap items-center gap-1.5">
                                <span
                                  className="px-2.5 py-0.5 rounded-full text-xs font-bold"
                                  style={{
                                    backgroundColor: p.isSubscribed ? t.goodSoft : t.neutralSoft,
                                    color: p.isSubscribed ? t.good : t.textMuted
                                  }}
                                >
                                  {p.isSubscribed ? '✅ مشترك' : 'غير مشترك'}
                                </span>
                                {p.isSubscribed && p.studentType && (
                                  <span
                                    className="px-2 py-0.5 rounded-full text-[11px] font-extrabold"
                                    style={{
                                      backgroundColor: p.studentType === 'renewal' ? t.tealSoft : t.goodSoft,
                                      color: p.studentType === 'renewal' ? t.teal : t.good
                                    }}
                                  >
                                    {p.studentType === 'renewal' ? '🔵 تجديد' : '🟢 جديد'}
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="py-2.5 px-4 font-bold" style={{ color: t.accent }}>{p.sources}</td>
                            <td className="py-2.5 px-4 font-bold tabular-nums" style={{ color: t.textPrimary }}>{p.ordersCount}</td>
                            <td className="py-2.5 px-4 font-extrabold tabular-nums" style={{ color: p.totalRevenue > 0 ? t.good : t.textMuted }}>
                              {Math.round(p.totalRevenue).toLocaleString()} ج
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  {filteredPhones.length > phoneLimit && (
                    <div className="text-center">
                      <button
                        onClick={() => setPhoneLimit((prev) => prev + 500)}
                        className="px-4 py-2 rounded-xl text-xs font-extrabold border cursor-pointer"
                        style={{ backgroundColor: t.appliedBg, borderColor: t.accent, color: t.accent }}
                      >
                        عرض المزيد ({phoneLimit.toLocaleString()} من {filteredPhones.length.toLocaleString()})
                      </button>
                    </div>
                  )}
                </div>
              )
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
