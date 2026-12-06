import React, { useState, useMemo } from 'react';
import { Users, X, Search, CheckSquare, Square, FolderPlus, Save, Trash2, CheckCircle2 } from 'lucide-react';

export default function TeamsModal({
  open,
  onClose,
  t,
  lang = 'ar',
  data,
  globalRankMap,
  savedTeamsComparison,
  activeTeamId,
  selectedAgentIds,
  setSelectedAgentIds,
  newTeamName,
  setNewTeamName,
  savingTeams,
  teamFeedback,
  onSelectTeam,
  onCreateNewTeam,
  onUpdateCurrentTeam,
  onDeleteTeam,
  onClearSelection
}) {
  const isEn = lang === 'en';
  const cur = isEn ? 'EGP' : 'ج';
  const [search, setSearch] = useState('');

  const selectedSet = useMemo(() => new Set(selectedAgentIds), [selectedAgentIds]);

  const filteredAgents = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return data;
    return data.filter(
      (r) =>
        (r.employeeName && r.employeeName.toLowerCase().includes(q)) ||
        (r.employeeId && r.employeeId.toLowerCase().includes(q))
    );
  }, [data, search]);

  if (!open) return null;

  const toggle = (empId) => {
    setSelectedAgentIds((prev) => (prev.includes(empId) ? prev.filter((id) => id !== empId) : [...prev, empId]));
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
          <div className="flex items-center gap-3">
            <div className="p-2.5 rounded-2xl" style={{ backgroundColor: t.accent, color: '#FDFBF7' }}>
              <Users size={20} />
            </div>
            <div>
              <h2 className="text-lg font-black">
                {isEn ? 'Manage & Build Sales Teams' : 'إدارة وتكوين تيمات السيلز'}
              </h2>
              <p className="text-xs font-semibold" style={{ color: t.textSecondary }}>
                {isEn
                  ? 'Compare saved teams side-by-side or select sales reps to save and filter as a team'
                  : 'قارن بين التيمات المحفوظة أو اختار مجموعة سيلز واحفظهم كتيم لمتابعة تارجتهم بضغطة واحدة'}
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

        <div className="p-5 overflow-y-auto space-y-5">
          {/* Saved Teams Comparison Grid */}
          {savedTeamsComparison.length > 0 && (
            <div className="space-y-2">
              <div className="text-xs font-extrabold" style={{ color: t.textSecondary }}>
                {isEn
                  ? `Saved Teams (${savedTeamsComparison.length}) — Click any team to apply filter:`
                  : `التيمات المحفوظة (${savedTeamsComparison.length}) — اضغط على أي تيم لتفعيل فلتره:`}
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5">
                {savedTeamsComparison.map((tm) => {
                  const isActive = activeTeamId === tm.id;
                  return (
                    <div
                      key={tm.id}
                      onClick={() => {
                        onSelectTeam(tm);
                        onClose();
                      }}
                      className="p-3.5 rounded-2xl border cursor-pointer transition-all space-y-2"
                      style={{
                        backgroundColor: isActive ? t.appliedBg : t.altRowBg,
                        borderColor: isActive ? t.accent : t.cardBorder
                      }}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="font-extrabold text-sm truncate" style={{ color: t.textPrimary }}>
                          👥 {tm.name}
                        </span>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <span className="text-[11px] font-bold px-2 py-0.5 rounded-full" style={{ backgroundColor: t.inputBg, color: t.textSecondary }}>
                            {tm.membersCount} {isEn ? 'reps' : 'سيلز'}
                          </span>
                          <button
                            onClick={(e) => onDeleteTeam(tm.id, tm.name, e)}
                            className="p-1 rounded-lg cursor-pointer"
                            style={{ color: t.berry }}
                            title={isEn ? 'Delete team' : 'حذف التيم'}
                          >
                            <Trash2 size={13} />
                          </button>
                        </div>
                      </div>
                      <div className="flex items-center justify-between text-xs font-extrabold tabular-nums">
                        <span style={{ color: t.good }}>{Math.round(tm.totalRev).toLocaleString()} {cur}</span>
                        <span style={{ color: t.amber }}>{tm.points} {isEn ? 'pts' : 'نقطة'}</span>
                        <span style={{ color: t.textSecondary }}>{tm.totalOrders} {isEn ? 'ord' : 'أوردر'}</span>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          {/* Create / Edit Team Bar */}
          <div className="p-4 rounded-2xl border space-y-3" style={{ backgroundColor: t.altRowBg, borderColor: t.cardBorder }}>
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs font-extrabold" style={{ color: t.textPrimary }}>
                {isEn
                  ? `Select Sales Reps (${selectedAgentIds.length} selected):`
                  : `تحديد السيلز (${selectedAgentIds.length} محدد):`}
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <input
                  type="text"
                  placeholder={isEn ? 'Team name (e.g. Bassant Team)...' : 'اكتب اسم التيم (مثلاً: تيم بسنت)...'}
                  value={newTeamName}
                  onChange={(e) => setNewTeamName(e.target.value)}
                  className="px-3 py-1.5 rounded-xl border text-xs font-bold w-48 focus:outline-none"
                  style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
                />
                <button
                  onClick={onCreateNewTeam}
                  disabled={savingTeams || selectedAgentIds.length === 0}
                  className="px-3.5 py-1.5 rounded-xl text-xs font-extrabold flex items-center gap-1 cursor-pointer disabled:opacity-40"
                  style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
                >
                  <FolderPlus size={14} />
                  <span>{isEn ? 'Save New Team' : 'حفظ كتيم جديد'}</span>
                </button>
                {activeTeamId && (
                  <button
                    onClick={onUpdateCurrentTeam}
                    disabled={savingTeams}
                    className="px-3.5 py-1.5 rounded-xl text-xs font-extrabold flex items-center gap-1 cursor-pointer"
                    style={{ backgroundColor: t.good, color: '#FDFBF7' }}
                  >
                    <Save size={14} />
                    <span>{isEn ? 'Update Team' : 'تحديث التيم'}</span>
                  </button>
                )}
                {selectedAgentIds.length > 0 && (
                  <button
                    onClick={onClearSelection}
                    className="px-3 py-1.5 rounded-xl text-xs font-bold border cursor-pointer"
                    style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.berry }}
                  >
                    {isEn ? 'Clear' : 'مسح التحديد'}
                  </button>
                )}
              </div>
            </div>

            {teamFeedback && (
              <div
                className="px-3 py-2 rounded-xl text-xs font-bold flex items-center gap-1.5"
                style={{ backgroundColor: t.goodSoft, color: t.good }}
              >
                <CheckCircle2 size={14} />
                <span>{teamFeedback}</span>
              </div>
            )}

            {/* Search & Agent Checkboxes */}
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="relative w-full sm:w-64">
                <Search
                  size={14}
                  className={`absolute ${isEn ? 'left-3' : 'right-3'} top-1/2 -translate-y-1/2`}
                  style={{ color: t.textMuted }}
                />
                <input
                  type="text"
                  placeholder={isEn ? 'Search sales rep...' : 'ابحث باسم السيلز...'}
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  className={`w-full ${isEn ? 'pl-9 pr-3' : 'pr-9 pl-3'} py-1.5 rounded-xl border text-xs focus:outline-none`}
                  style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
                />
              </div>
              <button
                onClick={() => {
                  const ids = filteredAgents.map((r) => r.employeeId);
                  setSelectedAgentIds((prev) => Array.from(new Set([...prev, ...ids])));
                }}
                className="px-3 py-1.5 rounded-xl text-xs font-bold border cursor-pointer"
                style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textSecondary }}
              >
                {isEn ? `Select Shown (${filteredAgents.length})` : `تحديد الظاهرين (${filteredAgents.length})`}
              </button>
            </div>

            <div className={`grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-2 max-h-64 overflow-y-auto ${isEn ? 'pr-1' : 'pl-1'}`}>
              {filteredAgents.map((row) => {
                const checked = selectedSet.has(row.employeeId);
                const rank = globalRankMap.get(row.employeeId);
                return (
                  <div
                    key={row.employeeId}
                    onClick={() => toggle(row.employeeId)}
                    className="p-2.5 rounded-xl border flex items-center gap-2 cursor-pointer transition-all"
                    style={{
                      backgroundColor: checked ? t.appliedBg : t.cardBg,
                      borderColor: checked ? t.accent : t.cardBorder
                    }}
                  >
                    {checked ? (
                      <CheckSquare size={16} style={{ color: t.accent }} className="shrink-0" />
                    ) : (
                      <Square size={16} style={{ color: t.textMuted }} className="shrink-0" />
                    )}
                    <div className="min-w-0 flex-1">
                      <div className="text-xs font-extrabold truncate flex items-center gap-1" style={{ color: t.textPrimary }}>
                        {rank && (
                          <span className="text-[10px] font-black px-1.5 py-0.2 rounded" style={{ backgroundColor: t.accentSoft, color: t.accent }}>
                            #{rank}
                          </span>
                        )}
                        <span className="truncate">{row.employeeName}</span>
                      </div>
                      <div className="text-[10px] tabular-nums" style={{ color: t.textMuted }}>
                        {Math.round(row.Total_Revenue).toLocaleString()} {cur} • 🟢 {row.New_Students || 0} / 🔵 {row.Renewal_Students || 0}
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
