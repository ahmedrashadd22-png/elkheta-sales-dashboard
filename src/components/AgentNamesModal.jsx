import React, { useState, useMemo, useEffect, useRef } from 'react';
import {
  UserPlus,
  Edit3,
  X,
  Search,
  CheckCircle2,
  AlertCircle,
  RotateCcw,
  Save,
  Sparkles
} from 'lucide-react';

function isRepUnnamed(row) {
  const name = String(row?.employeeName || '').trim();
  const id = String(row?.employeeId || '').trim();
  return !name || name === id;
}

export default function AgentNamesModal({
  open,
  onClose,
  t,
  lang = 'ar',
  data = [],
  customAgentNames = {},
  initialEmpId = '',
  savingName = false,
  onSaveAgentName
}) {
  const isEn = lang === 'en';
  const cur = isEn ? 'EGP' : 'ج';

  const [codeInput, setCodeInput] = useState('');
  const [nameInput, setNameInput] = useState('');
  const [filterTab, setFilterTab] = useState('all'); // 'unnamed' | 'all' | 'custom'
  const [search, setSearch] = useState('');
  const [feedback, setFeedback] = useState('');
  const [localError, setLocalError] = useState('');

  const nameInputRef = useRef(null);
  const codeInputRef = useRef(null);

  const agentByLowerId = useMemo(() => {
    const map = new Map();
    data.forEach((row) => {
      if (row?.employeeId) {
        map.set(String(row.employeeId).toLowerCase(), row);
      }
    });
    return map;
  }, [data]);

  const unnamedCount = useMemo(() => data.filter(isRepUnnamed).length, [data]);
  const customCount = useMemo(
    () => Object.keys(customAgentNames || {}).filter((k) => String(customAgentNames[k] || '').trim()).length,
    [customAgentNames]
  );

  // Sync initial selection whenever modal opens or initialEmpId changes
  useEffect(() => {
    if (!open) return;
    setFeedback('');
    setLocalError('');
    setSearch('');

    if (initialEmpId) {
      const target = agentByLowerId.get(String(initialEmpId).toLowerCase());
      const resolvedId = target?.employeeId || initialEmpId;
      const currentName = target && !isRepUnnamed(target) ? target.employeeName : '';
      setCodeInput(resolvedId);
      setNameInput(currentName);
      setFilterTab('all');
      setTimeout(() => nameInputRef.current?.focus(), 60);
    } else {
      setCodeInput('');
      setNameInput('');
      setFilterTab(unnamedCount > 0 ? 'unnamed' : 'all');
      setTimeout(() => codeInputRef.current?.focus(), 60);
    }
  }, [open, initialEmpId]);

  const matchedAgent = useMemo(() => {
    const raw = codeInput.trim().toLowerCase();
    if (!raw) return null;
    return agentByLowerId.get(raw) || null;
  }, [codeInput, agentByLowerId]);

  const filteredAgents = useMemo(() => {
    const q = search.trim().toLowerCase();
    return data.filter((row) => {
      const unnamed = isRepUnnamed(row);
      const isCustom = Boolean(customAgentNames?.[row.employeeId]);
      if (filterTab === 'unnamed' && !unnamed) return false;
      if (filterTab === 'custom' && !isCustom) return false;
      if (!q) return true;
      return (
        (row.employeeName && row.employeeName.toLowerCase().includes(q)) ||
        (row.employeeId && row.employeeId.toLowerCase().includes(q))
      );
    });
  }, [data, filterTab, search, customAgentNames]);

  if (!open) return null;

  const handleSelectRowForEdit = (row) => {
    setCodeInput(row.employeeId);
    setNameInput(isRepUnnamed(row) ? '' : row.employeeName || '');
    setFeedback('');
    setLocalError('');
    setTimeout(() => {
      nameInputRef.current?.focus();
      nameInputRef.current?.select();
    }, 30);
  };

  const handleSubmit = async (e) => {
    if (e) e.preventDefault();
    setFeedback('');
    setLocalError('');

    const trimmedCode = codeInput.trim();
    const trimmedName = nameInput.trim();
    if (!trimmedCode) {
      setLocalError(isEn ? 'Please select or enter an employee code first.' : 'يرجى اختيار أو كتابة كود الموظف أولاً.');
      return;
    }
    if (!matchedAgent) {
      setLocalError(
        isEn
          ? `Code "${trimmedCode}" does not exist in the current dashboard.`
          : `الكود "${trimmedCode}" غير موجود حالياً في الداشبورد.`
      );
      return;
    }
    if (!trimmedName) {
      setLocalError(isEn ? 'Please enter the employee display name.' : 'يرجى كتابة اسم الموظف.');
      return;
    }

    try {
      const res = await onSaveAgentName(matchedAgent.employeeId, trimmedName);
      const savedMode = res?.saveResult?.mode === 'supabase';
      setFeedback(
        isEn
          ? `Saved "${trimmedName}" for ${matchedAgent.employeeId}${savedMode ? ' (Synced to Supabase)' : ' (Saved locally)'}.`
          : `تم حفظ الاسم "${trimmedName}" للكود ${matchedAgent.employeeId}${savedMode ? ' (ومزامنته مع Supabase)' : ' (محلياً)'}.`
      );
      if (!initialEmpId) {
        setCodeInput('');
        setNameInput('');
      }
    } catch (err) {
      setLocalError(err?.message || (isEn ? 'Failed to save employee name.' : 'تعذر حفظ اسم الموظف.'));
    }
  };

  const handleRevertCustomName = async (empId) => {
    setFeedback('');
    setLocalError('');
    try {
      await onSaveAgentName(empId, '');
      if (matchedAgent?.employeeId === empId) {
        setNameInput('');
      }
      setFeedback(
        isEn ? `Reverted custom name for ${empId}.` : `تم مسح التسمية المخصصة للكود ${empId}.`
      );
    } catch (err) {
      setLocalError(err?.message || (isEn ? 'Failed to revert name.' : 'تعذر مسح الاسم المخصص.'));
    }
  };

  return (
    <div
      onClick={onClose}
      className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/55 backdrop-blur-xs"
      dir={isEn ? 'ltr' : 'rtl'}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-4xl max-h-[90vh] rounded-3xl border flex flex-col overflow-hidden shadow-2xl"
        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
      >
        {/* Header */}
        <div
          className="px-6 py-4 border-b flex items-center justify-between gap-3"
          style={{ backgroundColor: t.appliedBg, borderColor: t.cardBorder }}
        >
          <div className="flex items-center gap-3 min-w-0">
            <div className="p-2.5 rounded-2xl shrink-0" style={{ backgroundColor: t.accent, color: '#FDFBF7' }}>
              <UserPlus size={20} />
            </div>
            <div className="min-w-0">
              <h2 className="text-lg font-black truncate">
                {isEn ? 'Assign & Edit Sales Rep Names' : 'إضافة وتعديل أسماء السيلز بالأكواد'}
              </h2>
              <p className="text-xs font-semibold truncate" style={{ color: t.textSecondary }}>
                {isEn
                  ? 'Add a display name for any existing employee code in the dashboard — syncs across all pages'
                  : 'أضف أو عدّل اسم أي موظف كوده موجود بالفعل في الداشبورد — التعديل بيسمّع في كل الصفحات ويتحفظ سحابياً'}
              </p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-2 rounded-xl border cursor-pointer shrink-0"
            style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
            title={isEn ? 'Close' : 'إغلاق'}
          >
            <X size={18} />
          </button>
        </div>

        <div className="p-5 overflow-y-auto space-y-5">
          {/* Quick Assign / Edit Form */}
          <form
            onSubmit={handleSubmit}
            className="p-4 rounded-2xl border space-y-3"
            style={{ backgroundColor: t.altRowBg, borderColor: t.cardBorder }}
          >
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs font-extrabold flex items-center gap-1.5" style={{ color: t.textPrimary }}>
                <Sparkles size={14} style={{ color: t.accent }} />
                <span>
                  {isEn ? 'Assign Name to Existing Code:' : 'تسمية كود موظف موجود بالفعل:'}
                </span>
              </div>
              {unnamedCount > 0 && (
                <span
                  className="px-2.5 py-0.5 rounded-full text-[11px] font-extrabold"
                  style={{ backgroundColor: t.amberSoft, color: t.amber }}
                >
                  {isEn ? `${unnamedCount} codes without a name` : `${unnamedCount} كود بدون اسم`}
                </span>
              )}
            </div>

            <div className="grid grid-cols-1 md:grid-cols-12 gap-2.5 items-start">
              {/* Employee Code Input + Datalist */}
              <div className="md:col-span-5 space-y-1">
                <label className="block text-[11px] font-extrabold" style={{ color: t.textSecondary }}>
                  {isEn ? 'Employee Code (EMP-...)' : 'كود الموظف (Code)'}
                </label>
                <input
                  ref={codeInputRef}
                  type="text"
                  list="elkheta-existing-agent-codes"
                  dir="ltr"
                  value={codeInput}
                  onChange={(e) => {
                    const val = e.target.value;
                    setCodeInput(val);
                    const found = agentByLowerId.get(val.trim().toLowerCase());
                    if (found && !isRepUnnamed(found)) {
                      setNameInput(found.employeeName);
                    }
                  }}
                  placeholder={isEn ? 'Paste or pick EMP-...' : 'اكتب أو اختر كود EMP-...'}
                  className="w-full px-3 py-2 rounded-xl border text-xs font-mono font-bold focus:outline-none"
                  style={{
                    backgroundColor: t.cardBg,
                    borderColor: codeInput.trim()
                      ? matchedAgent
                        ? t.good
                        : t.berry
                      : t.cardBorder,
                    color: t.textPrimary
                  }}
                />
                <datalist id="elkheta-existing-agent-codes">
                  {data.map((row) => (
                    <option key={row.employeeId} value={row.employeeId}>
                      {isRepUnnamed(row)
                        ? `${row.employeeId} (${isEn ? 'Unnamed' : 'بدون اسم'} • ${row.Total_Leads} leads)`
                        : `${row.employeeName} (${row.employeeId})`}
                    </option>
                  ))}
                </datalist>
              </div>

              {/* Employee Display Name Input */}
              <div className="md:col-span-5 space-y-1">
                <label className="block text-[11px] font-extrabold" style={{ color: t.textSecondary }}>
                  {isEn ? 'Employee Name' : 'اسم الموظف'}
                </label>
                <input
                  ref={nameInputRef}
                  type="text"
                  value={nameInput}
                  onChange={(e) => setNameInput(e.target.value)}
                  placeholder={isEn ? 'e.g. Sara Ahmed' : 'مثلاً: سارة أحمد'}
                  className="w-full px-3 py-2 rounded-xl border text-xs font-bold focus:outline-none"
                  style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
                />
              </div>

              {/* Submit Button */}
              <div className="md:col-span-2 md:pt-5 flex items-center gap-1.5">
                <button
                  type="submit"
                  disabled={savingName || !matchedAgent || !nameInput.trim()}
                  className="w-full px-3.5 py-2 rounded-xl text-xs font-extrabold flex items-center justify-center gap-1.5 cursor-pointer disabled:opacity-40 transition-opacity"
                  style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
                >
                  <Save size={14} />
                  <span>{savingName ? (isEn ? 'Saving...' : 'جاري الحفظ...') : isEn ? 'Save' : 'حفظ'}</span>
                </button>
              </div>
            </div>

            {/* Live Match Status Helper */}
            {codeInput.trim() && (
              <div
                className="px-3 py-2 rounded-xl text-[11px] font-bold flex flex-wrap items-center justify-between gap-2"
                style={{
                  backgroundColor: matchedAgent ? t.goodSoft : t.BerrySoft,
                  color: matchedAgent ? t.good : t.berry
                }}
              >
                {matchedAgent ? (
                  <>
                    <span>
                      {isEn
                        ? `✅ Code exists in dashboard • Current: "${
                            isRepUnnamed(matchedAgent) ? 'Unnamed' : matchedAgent.employeeName
                          }" • ${matchedAgent.Total_Leads.toLocaleString()} leads • ${matchedAgent.Total_Orders.toLocaleString()} orders`
                        : `✅ الكود موجود في الداشبورد • الاسم الحالي: "${
                            isRepUnnamed(matchedAgent) ? 'بدون اسم' : matchedAgent.employeeName
                          }" • ${matchedAgent.Total_Leads.toLocaleString()} ليد • ${matchedAgent.Total_Orders.toLocaleString()} أوردر`}
                    </span>
                    {customAgentNames?.[matchedAgent.employeeId] && (
                      <button
                        type="button"
                        onClick={() => handleRevertCustomName(matchedAgent.employeeId)}
                        disabled={savingName}
                        className="px-2 py-0.5 rounded-lg border text-[10px] font-extrabold inline-flex items-center gap-1 cursor-pointer"
                        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.berry }}
                      >
                        <RotateCcw size={11} />
                        <span>{isEn ? 'Revert Custom Name' : 'إزالة التسمية المخصصة'}</span>
                      </button>
                    )}
                  </>
                ) : (
                  <span>
                    {isEn
                      ? `⚠️ "${codeInput.trim()}" is not in the current Leads dataset. Pick a code from the list below.`
                      : `⚠️ الكود "${codeInput.trim()}" غير موجود في داتا الموظفين الحالية — اختر كوداً من القائمة بالأسفل.`}
                  </span>
                )}
              </div>
            )}

            {feedback && (
              <div
                className="px-3 py-2 rounded-xl text-xs font-bold flex items-center gap-1.5"
                style={{ backgroundColor: t.goodSoft, color: t.good }}
              >
                <CheckCircle2 size={14} className="shrink-0" />
                <span>{feedback}</span>
              </div>
            )}

            {localError && (
              <div
                className="px-3 py-2 rounded-xl text-xs font-bold flex items-center gap-1.5"
                style={{ backgroundColor: t.BerrySoft, color: t.berry }}
              >
                <AlertCircle size={14} className="shrink-0" />
                <span>{localError}</span>
              </div>
            )}
          </form>

          {/* Existing Dashboard Codes List */}
          <div className="space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-1.5">
                {[
                  {
                    id: 'unnamed',
                    label: isEn ? `Unnamed (${unnamedCount})` : `بدون اسم (${unnamedCount})`,
                    highlight: unnamedCount > 0 ? t.amber : null
                  },
                  {
                    id: 'all',
                    label: isEn ? `All Reps (${data.length})` : `كل الموظفين (${data.length})`
                  },
                  {
                    id: 'custom',
                    label: isEn ? `Custom Names (${customCount})` : `المُعدّل يدوياً (${customCount})`,
                    highlight: customCount > 0 ? t.teal : null
                  }
                ].map((tab) => {
                  const active = filterTab === tab.id;
                  return (
                    <button
                      key={tab.id}
                      type="button"
                      onClick={() => setFilterTab(tab.id)}
                      className="px-3 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer transition-all"
                      style={{
                        backgroundColor: active ? tab.highlight || t.accent : t.inputBg,
                        borderColor: active ? tab.highlight || t.accent : t.cardBorder,
                        color: active ? '#FDFBF7' : t.textSecondary
                      }}
                    >
                      {tab.label}
                    </button>
                  );
                })}
              </div>

              <div className="relative w-full sm:w-64">
                <Search
                  size={14}
                  className={`absolute ${isEn ? 'left-3' : 'right-3'} top-1/2 -translate-y-1/2`}
                  style={{ color: t.textMuted }}
                />
                <input
                  type="text"
                  placeholder={isEn ? 'Search by code or name...' : 'ابحث بالكود EMP-... أو الاسم...'}
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  className={`w-full ${isEn ? 'pl-9 pr-3' : 'pr-9 pl-3'} py-1.5 rounded-xl border text-xs focus:outline-none`}
                  style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                />
              </div>
            </div>

            {filteredAgents.length === 0 ? (
              <div
                className="p-8 rounded-2xl border text-center text-xs font-bold"
                style={{ backgroundColor: t.altRowBg, borderColor: t.cardBorder, color: t.textMuted }}
              >
                {filterTab === 'unnamed' && unnamedCount === 0
                  ? isEn
                    ? 'All employees in the dashboard already have display names! Switch to "All Reps" to rename anyone.'
                    : 'كل الموظفين في الداشبورد ليهم أسماء بالفعل! اضغط "كل الموظفين" لو حابب تعدّل اسم أي حد.'
                  : isEn
                  ? 'No matching employee codes found.'
                  : 'لا توجد نتائج مطابقة للبحث.'}
              </div>
            ) : (
              <div className={`grid grid-cols-1 md:grid-cols-2 gap-2 max-h-72 overflow-y-auto ${isEn ? 'pr-1' : 'pl-1'}`}>
                {filteredAgents.map((row) => {
                  const unnamed = isRepUnnamed(row);
                  const isCustom = Boolean(customAgentNames?.[row.employeeId]);
                  const isSelected = matchedAgent?.employeeId === row.employeeId;

                  return (
                    <div
                      key={row.employeeId}
                      onClick={() => handleSelectRowForEdit(row)}
                      className="p-3 rounded-2xl border flex items-center justify-between gap-2.5 cursor-pointer transition-all"
                      style={{
                        backgroundColor: isSelected ? t.appliedBg : t.altRowBg,
                        borderColor: isSelected ? t.accent : unnamed ? t.amber : t.cardBorder
                      }}
                    >
                      <div className="min-w-0 flex-1">
                        <div className="flex flex-wrap items-center gap-1.5">
                          {unnamed ? (
                            <span
                              className="px-2 py-0.5 rounded-md text-[11px] font-extrabold"
                              style={{ backgroundColor: t.amberSoft, color: t.amber }}
                            >
                              {isEn ? 'Unnamed Code' : 'كود بدون اسم'}
                            </span>
                          ) : (
                            <span className="text-xs font-black truncate" style={{ color: t.textPrimary }}>
                              {row.employeeName}
                            </span>
                          )}
                          {isCustom && (
                            <span
                              className="px-1.5 py-0.5 rounded text-[10px] font-extrabold"
                              style={{ backgroundColor: t.tealSoft, color: t.teal }}
                            >
                              {isEn ? 'Custom' : 'يدوي'}
                            </span>
                          )}
                        </div>
                        <div className="text-[11px] font-mono truncate mt-0.5" style={{ color: t.textMuted }} dir="ltr">
                          {row.employeeId}
                        </div>
                        <div className="text-[10px] font-bold tabular-nums mt-0.5" style={{ color: t.textSecondary }}>
                          {row.Total_Leads.toLocaleString()} {isEn ? 'leads' : 'ليد'} • {row.Total_Orders.toLocaleString()}{' '}
                          {isEn ? 'orders' : 'أوردر'} • {Math.round(row.Total_Revenue).toLocaleString()} {cur}
                        </div>
                      </div>

                      <div className="flex items-center gap-1 shrink-0">
                        {isCustom && (
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              handleRevertCustomName(row.employeeId);
                            }}
                            disabled={savingName}
                            title={isEn ? 'Revert custom name' : 'مسح التسمية اليدوية'}
                            className="p-1.5 rounded-xl border cursor-pointer"
                            style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.berry }}
                          >
                            <RotateCcw size={13} />
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            handleSelectRowForEdit(row);
                          }}
                          className="px-2.5 py-1.5 rounded-xl border text-[11px] font-extrabold flex items-center gap-1 cursor-pointer"
                          style={{
                            backgroundColor: unnamed ? t.accent : t.cardBg,
                            borderColor: unnamed ? t.accent : t.cardBorder,
                            color: unnamed ? '#FDFBF7' : t.textPrimary
                          }}
                        >
                          <Edit3 size={12} />
                          <span>{unnamed ? (isEn ? 'Add Name' : 'إضافة اسم') : isEn ? 'Edit' : 'تعديل'}</span>
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
