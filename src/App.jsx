import React, { useState, useEffect, useMemo } from 'react';
import * as XLSX from 'xlsx';
import {
  Upload,
  Calendar,
  Search,
  Download,
  RefreshCw,
  Users,
  DollarSign,
  TrendingUp,
  Award,
  AlertCircle,
  Filter,
  RotateCcw,
  Sun,
  Moon,
  Sparkles,
  LayoutDashboard,
  CheckSquare,
  Square,
  Eye,
  Cloud,
  Database,
  ChevronRight,
  ChevronLeft,
  BarChart3,
  HelpCircle,
  ArrowUpDown,
  X
} from 'lucide-react';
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
  loadCloudDb,
  computePerformanceFromCloudDb,
  processUploadedFilesInBrowser,
  clearCloudTable,
  getStoredTeams,
  saveTeamsToCloud,
  getUnmatchedOrdersFromCloudDb,
  getAgentSubscriptionsDetails,
  getStorageStatus
} from './cloudEngine';
import { THEMES } from './theme';
import ProductIntelligencePage from './ProductIntelligencePage';
import LeadSourcesPage from './LeadSourcesPage';
import AgentInspectorModal from './components/AgentInspectorModal';
import DataUploadModal from './components/DataUploadModal';
import TeamsModal from './components/TeamsModal';
import SupabaseModal from './components/SupabaseModal';

function App() {
  const [darkMode, setDarkMode] = useState(() => localStorage.getItem('warm_clay_theme') === 'dark');
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const t = darkMode ? THEMES.dark : THEMES.light;

  useEffect(() => {
    localStorage.setItem('warm_clay_theme', darkMode ? 'dark' : 'light');
  }, [darkMode]);

  const [activePage, setActivePage] = useState('overview'); // 'overview' | 'intelligence' | 'sources'

  // Upload & Modals State
  const [files, setFiles] = useState({ leads: null, payment: null });
  const [paymentMode, setPaymentMode] = useState('replace');
  const [showUploadModal, setShowUploadModal] = useState(false);
  const [showTeamsModal, setShowTeamsModal] = useState(false);
  const [showSupabaseModal, setShowSupabaseModal] = useState(false);
  const [storageStatus, setStorageStatus] = useState(() => getStorageStatus());

  // Period, Student Type, Sort & View Controls
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [customDateMode, setCustomDateMode] = useState(false);
  const [studentTypeFilter, setStudentTypeFilter] = useState('all'); // 'all' | 'new' | 'renewal'
  const [tableSortBy, setTableSortBy] = useState('revenue'); // 'revenue' | 'new_students' | 'renewal_students' | 'orders' | 'points' | 'conv'
  const [searchQuery, setSearchQuery] = useState('');
  const [showChart, setShowChart] = useState(true);
  const [chartViewMode, setChartViewMode] = useState('student_type'); // 'student_type' | 'channel'

  // Hover Tooltips (matching Pages 2 & 3)
  const [tooltipsEnabled, setTooltipsEnabled] = useState(true);
  const [hoverInfo, setHoverInfo] = useState(null);

  // Core Data State
  const [cloudDbState, setCloudDbState] = useState(null);
  const [data, setData] = useState([]);
  const [dbSummary, setDbSummary] = useState(null);
  const [periodSummary, setPeriodSummary] = useState(null);
  const [uploadReport, setUploadReport] = useState(null);
  const [loading, setLoading] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [error, setError] = useState('');

  // Teams & Selection State
  const [savedTeams, setSavedTeams] = useState(() => getStoredTeams(null));
  const [activeTeamId, setActiveTeamId] = useState(null);
  const [selectedAgentIds, setSelectedAgentIds] = useState([]);
  const [newTeamName, setNewTeamName] = useState('');
  const [savingTeams, setSavingTeams] = useState(false);
  const [teamFeedback, setTeamFeedback] = useState('');
  const [filterTableByTeam, setFilterTableByTeam] = useState(false);

  // Magic Eye State
  const [inspectedAgent, setInspectedAgent] = useState(null);

  // Tooltip Helpers
  const openTip = (e, info) => {
    if (!tooltipsEnabled || !info) return;
    const rect = e.currentTarget.getBoundingClientRect();
    const cardWidth = 310;
    const half = cardWidth / 2;
    const vw = typeof window !== 'undefined' ? window.innerWidth : 1280;
    const centerX = Math.max(half + 16, Math.min(vw - half - 16, rect.left + rect.width / 2));
    const showBelow = rect.top < 190;
    const anchorY = showBelow ? rect.bottom + 10 : rect.top - 10;
    setHoverInfo({ ...info, x: centerX, y: anchorY, showBelow });
  };
  const closeTip = () => {
    if (hoverInfo) setHoverInfo(null);
  };
  const tipProps = (title, desc, formula = '') => ({
    onMouseEnter: (e) => openTip(e, { title, desc, formula }),
    onMouseLeave: closeTip
  });

  // Core Computation
  const applyComputationFromDb = (db, start, end, stFilter = studentTypeFilter) => {
    if (!db) return;
    const result = computePerformanceFromCloudDb(db, start, end, stFilter);
    setData(result.data || []);
    setDbSummary(result.db_summary || null);
    setPeriodSummary(result.period_summary || null);
    if (inspectedAgent?.employeeId) {
      setInspectedAgent(getAgentSubscriptionsDetails(db, inspectedAgent.employeeId, start, end));
    }
  };

  const fetchPerformance = async (
    start = startDate,
    end = endDate,
    forceCloudRefresh = false,
    stFilter = studentTypeFilter
  ) => {
    setLoading(true);
    setError('');
    try {
      setStorageStatus(getStorageStatus());
      const db = await loadCloudDb(forceCloudRefresh);
      const cloudTeams = getStoredTeams(db);
      if (cloudTeams.length > 0) setSavedTeams(cloudTeams);
      setCloudDbState(db);
      applyComputationFromDb(db, start, end, stFilter);
    } catch (err) {
      setError(err.message || 'تعذر تحميل البيانات.');
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    fetchPerformance('', '', false, 'all');
  }, []);

  useEffect(() => {
    if (cloudDbState) {
      applyComputationFromDb(cloudDbState, startDate, endDate, studentTypeFilter);
    }
  }, [startDate, endDate, studentTypeFilter, cloudDbState]);

  // Upload & Clear Handlers
  const handleFileChange = (e, type) => {
    if (e.target.files && e.target.files[0]) {
      setFiles((prev) => ({ ...prev, [type]: e.target.files[0] }));
    }
  };

  const handleUploadAndSave = async () => {
    if (!files.leads && !files.payment) {
      setError('يرجى اختيار شيت الليدز أو شيت الاشتراكات (Subscriptions.xlsx) أولاً.');
      return;
    }
    setError('');
    setUploadReport(null);
    setUploading(true);
    try {
      const currentDb = await loadCloudDb(true);
      const { db: updatedDb, report } = await processUploadedFilesInBrowser(currentDb, {
        leadsFile: files.leads,
        paymentFile: files.payment,
        paymentMode
      });
      setCloudDbState(updatedDb);
      applyComputationFromDb(updatedDb, startDate, endDate, studentTypeFilter);
      setUploadReport(report || null);
      setFiles({ leads: null, payment: null });
    } catch (err) {
      setError(err.message || 'حدث خطأ أثناء معالجة الملفات.');
    } finally {
      setUploading(false);
    }
  };

  const handleClearTable = async (table, label) => {
    if (!window.confirm(`هل أنت متأكد من مسح (${label})؟`)) return;
    setLoading(true);
    try {
      const currentDb = await loadCloudDb(true);
      const updatedDb = await clearCloudTable(currentDb, table);
      setCloudDbState(updatedDb);
      applyComputationFromDb(updatedDb, startDate, endDate, studentTypeFilter);
      setUploadReport(null);
    } catch (err) {
      setError(err.message || 'تعذر المسح.');
    } finally {
      setLoading(false);
    }
  };

  // Period Dropdown Value
  const selectedPeriodValue = useMemo(() => {
    if (customDateMode) return 'custom';
    if (!startDate && !endDate) return 'all';
    const match = (dbSummary?.available_months || []).find(
      (m) => m.startDate === startDate && m.endDate === endDate
    );
    return match ? match.ym : 'custom';
  }, [startDate, endDate, customDateMode, dbSummary]);

  const handlePeriodSelectChange = (val) => {
    if (val === 'all') {
      setCustomDateMode(false);
      setStartDate('');
      setEndDate('');
    } else if (val === 'custom') {
      setCustomDateMode(true);
    } else {
      const m = (dbSummary?.available_months || []).find((x) => x.ym === val);
      if (m) {
        setCustomDateMode(false);
        setStartDate(m.startDate);
        setEndDate(m.endDate);
      }
    }
  };

  const handleResetAllFilters = () => {
    setCustomDateMode(false);
    setStartDate('');
    setEndDate('');
    setStudentTypeFilter('all');
    setSelectedAgentIds([]);
    setActiveTeamId(null);
    setNewTeamName('');
    setFilterTableByTeam(false);
    setSearchQuery('');
    setTableSortBy('revenue');
  };

  const hasAnyActiveFilter =
    Boolean(startDate || endDate) ||
    studentTypeFilter !== 'all' ||
    selectedAgentIds.length > 0 ||
    Boolean(searchQuery.trim());

  // Sorting & Filtering
  const sortRows = (rows) => {
    const copy = [...rows];
    if (tableSortBy === 'new_students') {
      copy.sort((a, b) => (b.New_Students || 0) - (a.New_Students || 0) || (b.New_Revenue || 0) - (a.New_Revenue || 0));
    } else if (tableSortBy === 'renewal_students') {
      copy.sort(
        (a, b) =>
          (b.Renewal_Students || 0) - (a.Renewal_Students || 0) ||
          (b.Renewal_Revenue || 0) - (a.Renewal_Revenue || 0)
      );
    } else if (tableSortBy === 'orders') {
      copy.sort((a, b) => (b.Total_Orders || 0) - (a.Total_Orders || 0) || (b.Total_Revenue || 0) - (a.Total_Revenue || 0));
    } else if (tableSortBy === 'points') {
      copy.sort((a, b) => (b.Points || 0) - (a.Points || 0));
    } else if (tableSortBy === 'conv') {
      copy.sort((a, b) => (b.Conversion_Rate || 0) - (a.Conversion_Rate || 0) || (b.Total_Orders || 0) - (a.Total_Orders || 0));
    } else {
      copy.sort((a, b) => (b.Total_Revenue || 0) - (a.Total_Revenue || 0) || (b.Total_Orders || 0) - (a.Total_Orders || 0));
    }
    return copy;
  };

  const globalRankMap = useMemo(() => {
    const map = new Map();
    data.forEach((row, idx) => {
      if (row.employeeId) map.set(row.employeeId, idx + 1);
    });
    return map;
  }, [data]);

  const filteredData = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const base = !q
      ? data
      : data.filter(
          (row) =>
            (row.employeeId && row.employeeId.toLowerCase().includes(q)) ||
            (row.employeeName && row.employeeName.toLowerCase().includes(q))
        );
    return sortRows(base);
  }, [data, searchQuery, tableSortBy]);

  // Teams Logic
  const selectedSet = useMemo(() => new Set(selectedAgentIds), [selectedAgentIds]);
  const toggleAgentSelection = (empId) => {
    setSelectedAgentIds((prev) => (prev.includes(empId) ? prev.filter((id) => id !== empId) : [...prev, empId]));
  };

  const selectedRows = useMemo(() => {
    return sortRows(data.filter((row) => selectedSet.has(row.employeeId)));
  }, [data, selectedSet, tableSortBy]);

  const teamStats = useMemo(() => {
    let leads = 0;
    let fawryOrders = 0;
    let fawryRev = 0;
    let vodaOrders = 0;
    let vodaRev = 0;
    let newStudents = 0;
    let renewalStudents = 0;
    let newRev = 0;
    let renewalRev = 0;
    for (let i = 0; i < selectedRows.length; i++) {
      const r = selectedRows[i];
      leads += Number(r.Total_Leads) || 0;
      fawryOrders += Number(r.Fawry_Orders) || 0;
      fawryRev += Number(r.Fawry_Revenue) || 0;
      vodaOrders += Number(r.Vodafone_Orders) || 0;
      vodaRev += Number(r.Vodafone_Revenue) || 0;
      newStudents += Number(r.New_Students) || 0;
      renewalStudents += Number(r.Renewal_Students) || 0;
      newRev += Number(r.New_Revenue) || 0;
      renewalRev += Number(r.Renewal_Revenue) || 0;
    }
    fawryRev = Math.round(fawryRev * 100) / 100;
    vodaRev = Math.round(vodaRev * 100) / 100;
    newRev = Math.round(newRev * 100) / 100;
    renewalRev = Math.round(renewalRev * 100) / 100;
    const totalOrders = fawryOrders + vodaOrders;
    const totalRev = Math.round((fawryRev + vodaRev) * 100) / 100;
    const points = Math.round((totalRev / 250) * 100) / 100;
    const convRate = leads > 0 ? Math.round((totalOrders / leads) * 10000) / 100 : 0;
    const denomStu = newStudents + renewalStudents;
    const newPct = denomStu > 0 ? Math.round((newStudents / denomStu) * 1000) / 10 : 0;
    const renewalPct = denomStu > 0 ? Math.round((renewalStudents / denomStu) * 1000) / 10 : 0;
    const topAgent =
      selectedRows.reduce((best, r) => (!best || (r.Total_Revenue || 0) > (best.Total_Revenue || 0) ? r : best), null) ||
      null;

    return {
      agentsCount: selectedRows.length,
      leads,
      fawryOrders,
      fawryRev,
      vodaOrders,
      vodaRev,
      totalOrders,
      totalRev,
      points,
      convRate,
      newStudents,
      renewalStudents,
      newRev,
      renewalRev,
      newPct,
      renewalPct,
      topAgent
    };
  }, [selectedRows]);

  const savedTeamsComparison = useMemo(() => {
    const byId = new Map(data.map((r) => [r.employeeId, r]));
    return savedTeams.map((tm) => {
      let leads = 0;
      let fOrd = 0;
      let fRev = 0;
      let vOrd = 0;
      let vRev = 0;
      (tm.memberIds || []).forEach((id) => {
        const r = byId.get(id);
        if (r) {
          leads += Number(r.Total_Leads) || 0;
          fOrd += Number(r.Fawry_Orders) || 0;
          fRev += Number(r.Fawry_Revenue) || 0;
          vOrd += Number(r.Vodafone_Orders) || 0;
          vRev += Number(r.Vodafone_Revenue) || 0;
        }
      });
      const totOrd = fOrd + vOrd;
      const totRev = Math.round((fRev + vRev) * 100) / 100;
      return {
        ...tm,
        membersCount: (tm.memberIds || []).length,
        leads,
        fawryOrders: fOrd,
        fawryRev: Math.round(fRev * 100) / 100,
        vodaOrders: vOrd,
        vodaRev: Math.round(vRev * 100) / 100,
        totalOrders: totOrd,
        totalRev: totRev,
        points: Math.round((totRev / 250) * 100) / 100,
        convRate: leads > 0 ? Math.round((totOrd / leads) * 10000) / 100 : 0
      };
    });
  }, [savedTeams, data]);

  const handleSelectTeam = (team) => {
    setActiveTeamId(team.id);
    setSelectedAgentIds(team.memberIds || []);
    setNewTeamName(team.name);
    setFilterTableByTeam(true);
    setTeamFeedback('');
  };

  const handleTeamDropdownChange = (val) => {
    if (val === 'all') {
      setSelectedAgentIds([]);
      setActiveTeamId(null);
      setNewTeamName('');
      setFilterTableByTeam(false);
    } else {
      const tm = savedTeamsComparison.find((x) => x.id === val);
      if (tm) handleSelectTeam(tm);
    }
  };

  const handleCreateNewTeam = async () => {
    const trimmed = newTeamName.trim();
    if (!trimmed) return setError('يرجى إدخال اسم التيم أولاً.');
    if (selectedAgentIds.length === 0) return setError('يرجى تحديد موظف سيلز واحد على الأقل.');
    setError('');
    setSavingTeams(true);
    try {
      const newTeam = { id: `team_${Date.now()}`, name: trimmed, memberIds: [...selectedAgentIds] };
      const nextTeams = [...savedTeams, newTeam];
      setSavedTeams(nextTeams);
      setActiveTeamId(newTeam.id);
      await saveTeamsToCloud(nextTeams);
      setTeamFeedback(`تم حفظ "${trimmed}" (${selectedAgentIds.length} سيلز) بنجاح!`);
    } catch (_) {
      setTeamFeedback(`تم حفظ "${trimmed}" محلياً!`);
    } finally {
      setSavingTeams(false);
    }
  };

  const handleUpdateCurrentTeam = async () => {
    if (!activeTeamId) return;
    const trimmed = newTeamName.trim();
    setSavingTeams(true);
    try {
      const nextTeams = savedTeams.map((tm) =>
        tm.id === activeTeamId ? { ...tm, name: trimmed || tm.name, memberIds: [...selectedAgentIds] } : tm
      );
      setSavedTeams(nextTeams);
      await saveTeamsToCloud(nextTeams);
      setTeamFeedback(`تم تحديث التيم (${selectedAgentIds.length} سيلز) بنجاح!`);
    } catch (_) {
      setTeamFeedback('تم تحديث التيم محلياً!');
    } finally {
      setSavingTeams(false);
    }
  };

  const handleDeleteTeam = async (teamId, teamName, e) => {
    e.stopPropagation();
    if (!window.confirm(`حذف تيم "${teamName}"؟`)) return;
    setSavingTeams(true);
    try {
      const nextTeams = savedTeams.filter((tm) => tm.id !== teamId);
      setSavedTeams(nextTeams);
      if (activeTeamId === teamId) {
        setActiveTeamId(null);
        setNewTeamName('');
      }
      await saveTeamsToCloud(nextTeams);
      setTeamFeedback(`تم حذف تيم "${teamName}".`);
    } finally {
      setSavingTeams(false);
    }
  };

  // Magic Eye Handler
  const handleInspectAgent = async (empId, e) => {
    if (e && e.stopPropagation) e.stopPropagation();
    if (!empId) return;
    try {
      const cloudDb = cloudDbState || (await loadCloudDb(false));
      setInspectedAgent(getAgentSubscriptionsDetails(cloudDb, empId, startDate, endDate));
    } catch (_) {
      setError('تعذر فتح تفاصيل السيلز.');
    }
  };

  // Excel Exports
  const exportRowsToExcel = (rowsToExport, filePrefix = 'Sales_Team_Performance', teamTitle = 'All Sales Agents') => {
    if (!rowsToExport || rowsToExport.length === 0) return;
    const filterLabel =
      studentTypeFilter === 'new'
        ? 'New Only (طلاب جدد فقط)'
        : studentTypeFilter === 'renewal'
        ? 'Renewal Only (تجديد فقط)'
        : 'All (الكل)';

    const exportRows = rowsToExport.map((row, idx) => ({
      '#': idx + 1,
      'الترتيب العام': `#${globalRankMap.get(row.employeeId) || idx + 1} / ${data.length}`,
      'موظف السيلز': row.employeeName || row.employeeId,
      'كود الموظف': row.employeeId || '-',
      'فلتر الطلاب': filterLabel,
      'الليدز': Number(row.Total_Leads) || 0,
      'طلاب جدد (New)': Number(row.New_Students) || 0,
      'نسبة New %': `${row.New_Pct ?? 0}%`,
      'إيراد New': Number(row.New_Revenue) || 0,
      'طلاب تجديد (Renewal)': Number(row.Renewal_Students) || 0,
      'نسبة Renewal %': `${row.Renewal_Pct ?? 0}%`,
      'إيراد Renewal': Number(row.Renewal_Revenue) || 0,
      'أوردرات فوري': Number(row.Fawry_Orders) || 0,
      'إيراد فوري': Number(row.Fawry_Revenue) || 0,
      'أوردرات فودافون': Number(row.Vodafone_Orders) || 0,
      'إيراد فودافون': Number(row.Vodafone_Revenue) || 0,
      'إجمالي الأوردرات': Number(row.Total_Orders) || 0,
      'إجمالي الإيراد': Number(row.Total_Revenue) || 0,
      'النقاط': Number(row.Points) || 0,
      'معدل التحويل': `${row.Conversion_Rate}%`
    }));

    const sum = (k) => rowsToExport.reduce((a, r) => a + (Number(r[k]) || 0), 0);
    const sumLeads = sum('Total_Leads');
    const sumNewStu = sum('New_Students');
    const sumRenStu = sum('Renewal_Students');
    const denom = sumNewStu + sumRenStu;
    const sumOrd = sum('Total_Orders');
    const sumRev = Math.round(sum('Total_Revenue') * 100) / 100;

    exportRows.push({
      '#': 'TOTAL',
      'الترتيب العام': '-',
      'موظف السيلز': `${teamTitle} (${rowsToExport.length} سيلز)`,
      'كود الموظف': '',
      'فلتر الطلاب': filterLabel,
      'الليدز': sumLeads,
      'طلاب جدد (New)': sumNewStu,
      'نسبة New %': `${denom > 0 ? ((sumNewStu / denom) * 100).toFixed(1) : '0.0'}%`,
      'إيراد New': Math.round(sum('New_Revenue') * 100) / 100,
      'طلاب تجديد (Renewal)': sumRenStu,
      'نسبة Renewal %': `${denom > 0 ? ((sumRenStu / denom) * 100).toFixed(1) : '0.0'}%`,
      'إيراد Renewal': Math.round(sum('Renewal_Revenue') * 100) / 100,
      'أوردرات فوري': sum('Fawry_Orders'),
      'إيراد فوري': Math.round(sum('Fawry_Revenue') * 100) / 100,
      'أوردرات فودافون': sum('Vodafone_Orders'),
      'إيراد فودافون': Math.round(sum('Vodafone_Revenue') * 100) / 100,
      'إجمالي الأوردرات': sumOrd,
      'إجمالي الإيراد': sumRev,
      'النقاط': Math.round((sumRev / 250) * 100) / 100,
      'معدل التحويل': `${sumLeads > 0 ? ((sumOrd / sumLeads) * 100).toFixed(2) : '0.00'}%`
    });

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(exportRows);
    ws['!views'] = [{ rightToLeft: true }];
    XLSX.utils.book_append_sheet(wb, ws, 'Sales Performance');

    const periodTag = startDate || endDate ? `${startDate || 'Start'}_to_${endDate || 'End'}` : 'All_Time';
    const filterTag =
      studentTypeFilter === 'new' ? '_NewOnly' : studentTypeFilter === 'renewal' ? '_RenewalOnly' : '';
    XLSX.writeFile(wb, `${filePrefix}${filterTag}_${periodTag}.xlsx`);
  };

  const handleDownloadUnmatchedExcel = async () => {
    try {
      const db = await loadCloudDb(false);
      const { unmatchedFawry, unmatchedVoda, allUnmatched } = getUnmatchedOrdersFromCloudDb(db, startDate, endDate);
      const fmt = (list) =>
        list.map((item, idx) => ({
          '#': idx + 1,
          'النوع': item.source,
          'رقم الطالب': item.phone,
          'رقم الدفع / ولي الأمر': item.parentPhone || '-',
          'الصف الدراسي': item.section || '-',
          'الباقة': item.package || '-',
          'المادة': item.subject || '-',
          'المبلغ': item.amount,
          'التاريخ': item.date
        }));
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(fmt(allUnmatched)), 'All Unmatched');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(fmt(unmatchedFawry)), 'Unmatched Fawry');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(fmt(unmatchedVoda)), 'Unmatched Vodafone');
      const periodTag = startDate || endDate ? `${startDate || 'Start'}_to_${endDate || 'End'}` : 'All_Time';
      XLSX.writeFile(wb, `Unmatched_Orders_${periodTag}.xlsx`);
    } catch (_) {
      setError('تعذر تحميل شيت غير المطابقين.');
    }
  };

  const handleExportInspectedAgentExcel = () => {
    if (!inspectedAgent) return;
    const wb = XLSX.utils.book_new();
    const subRows = inspectedAgent.allOrders.map((o, idx) => ({
      '#': idx + 1,
      'نوع الطالب': o.studentType === 'renewal' ? 'Renewal (تجديد)' : 'New (طالب جديد)',
      'أول دفع تاريخياً': o.firstEverDate || '-',
      'القناة': o.source,
      'الربط': o.matchType,
      'رقم الطالب': o.phone,
      'رقم الدفع / ولي الأمر': o.parentPhone,
      'الصف والباقة': o.studentName,
      'المادة': o.subject,
      'المبلغ': o.amount,
      'التاريخ': o.date
    }));
    const stuRows = (inspectedAgent.studentsList || []).map((s, idx) => ({
      '#': idx + 1,
      'رقم الطالب': s.studentPhone,
      'النوع': s.studentType === 'renewal' ? 'Renewal (تجديد)' : 'New (جديد)',
      'أول دفع': s.firstEverDate,
      'أوردرات الفترة': s.ordersCount,
      'إجمالي المدفوع': s.totalRevenue,
      'الصفوف': s.grades,
      'المواد': s.subjects,
      'السورس': s.leadSource
    }));
    const phoneRows = inspectedAgent.leadPhones.map((p, idx) => ({
      '#': idx + 1,
      'رقم الهاتف': p.phone,
      'الحالة': p.isSubscribed ? 'مشترك' : 'غير مشترك',
      'النوع': p.isSubscribed ? (p.studentType === 'renewal' ? 'Renewal' : 'New') : '-',
      'القنوات': p.sources,
      'الأوردرات': p.ordersCount,
      'إجمالي المدفوع': p.totalRevenue
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(stuRows.length ? stuRows : [{ Note: 'No students' }]), 'Unique Students');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(subRows.length ? subRows : [{ Note: 'No orders' }]), 'Subscriptions');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(phoneRows.length ? phoneRows : [{ Note: 'No leads' }]), 'All Lead Phones');
    const safeName = (inspectedAgent.employeeName || inspectedAgent.employeeId).replace(/[^a-zA-Z0-9_-]/g, '_');
    const periodTag = startDate || endDate ? `${startDate || 'Start'}_to_${endDate || 'End'}` : 'All_Time';
    XLSX.writeFile(wb, `Agent_${safeName}_${periodTag}.xlsx`);
  };

  // Computed Display Metrics for Page 1
  const isTeamMode = selectedRows.length > 0;
  const totalRevenue = periodSummary ? periodSummary.matched_total_revenue : 0;
  const totalOrders = periodSummary ? periodSummary.matched_total_orders : 0;
  const fawryRevenue = periodSummary ? periodSummary.matched_fawry_revenue : 0;
  const vodaRevenue = periodSummary ? periodSummary.matched_voda_revenue : 0;
  const fawryOrders = periodSummary ? periodSummary.matched_fawry_orders : 0;
  const vodaOrders = periodSummary ? periodSummary.matched_voda_orders : 0;

  const dispFawryRev = isTeamMode ? teamStats.fawryRev : fawryRevenue;
  const dispFawryOrd = isTeamMode ? teamStats.fawryOrders : fawryOrders;
  const dispVodaRev = isTeamMode ? teamStats.vodaRev : vodaRevenue;
  const dispVodaOrd = isTeamMode ? teamStats.vodaOrders : vodaOrders;
  const dispTotalRev = isTeamMode ? teamStats.totalRev : totalRevenue;
  const dispTotalOrd = isTeamMode ? teamStats.totalOrders : totalOrders;
  const dispPoints = Math.round((dispTotalRev / 250) * 10) / 10;
  const dispTopAgent = isTeamMode ? teamStats.topAgent : data[0] || null;

  const dispNewStu = isTeamMode ? teamStats.newStudents : periodSummary?.all_matched_new_students || 0;
  const dispRenStu = isTeamMode ? teamStats.renewalStudents : periodSummary?.all_matched_renewal_students || 0;
  const dispNewRev = isTeamMode ? teamStats.newRev : periodSummary?.all_matched_new_revenue || 0;
  const dispRenRev = isTeamMode ? teamStats.renewalRev : periodSummary?.all_matched_renewal_revenue || 0;
  const dispStuDenom = dispNewStu + dispRenStu;
  const dispNewPct = dispStuDenom > 0 ? Math.round((dispNewStu / dispStuDenom) * 100) : 0;
  const dispRenPct = dispStuDenom > 0 ? 100 - dispNewPct : 0;
  const fawryOrdPct = dispTotalOrd > 0 ? Math.round((dispFawryOrd / dispTotalOrd) * 100) : 50;

  const tableRowsToRender = isTeamMode && filterTableByTeam ? selectedRows : filteredData;

  const navItems = [
    { id: 'overview', title: 'التارجت والتيمات', sub: 'أداء السيلز و New/Renewal', icon: LayoutDashboard, color: t.accent, soft: t.accentSoft },
    { id: 'intelligence', title: 'المنتجات والباقات', sub: 'المواد والسلة المشتركة', icon: Sparkles, color: t.good, soft: t.goodSoft },
    { id: 'sources', title: 'السورسات وحاسبة الـ 1000', sub: 'مصادر الليدز والتجديد', icon: Award, color: t.teal, soft: t.tealSoft }
  ];

  return (
    <div
      className="min-h-screen transition-colors duration-200 flex flex-col lg:flex-row"
      style={{ backgroundColor: t.pageBg, color: t.textPrimary }}
      dir="rtl"
    >
      {/* 1. Full-Height Collapsible Right Sidebar */}
      <aside
        className={`w-full ${
          sidebarCollapsed ? 'lg:w-[76px]' : 'lg:w-[244px]'
        } shrink-0 lg:h-screen lg:sticky lg:top-0 border-b lg:border-b-0 lg:border-l transition-all duration-200 flex flex-col justify-between z-20`}
        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder }}
      >
        <div className="p-3.5 space-y-5">
          {/* Brand + Collapse */}
          <div className="flex items-center justify-between gap-2 pb-3.5 border-b" style={{ borderColor: t.cardBorder }}>
            <div className="flex items-center gap-2.5 min-w-0">
              <div
                className="w-10 h-10 rounded-xl flex items-center justify-center shrink-0 font-black"
                style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
              >
                <TrendingUp size={20} />
              </div>
              {!sidebarCollapsed && (
                <div className="min-w-0">
                  <div className="text-sm font-black leading-tight truncate" style={{ color: t.textPrimary }}>
                    مبيعات الخطة
                  </div>
                  <div className="text-[11px] font-semibold truncate" style={{ color: t.textMuted }}>
                    Sales Intelligence
                  </div>
                </div>
              )}
            </div>
            <button
              onClick={() => setSidebarCollapsed((c) => !c)}
              className="hidden lg:flex p-1.5 rounded-lg border cursor-pointer transition-colors"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textSecondary }}
              title={sidebarCollapsed ? 'توسيع القائمة' : 'تصغير القائمة'}
            >
              {sidebarCollapsed ? <ChevronLeft size={15} /> : <ChevronRight size={15} />}
            </button>
          </div>

          {/* Navigation */}
          <nav className="flex lg:flex-col gap-1.5 overflow-x-auto lg:overflow-visible">
            {navItems.map((item) => {
              const Icon = item.icon;
              const active = activePage === item.id;
              return (
                <button
                  key={item.id}
                  onClick={() => setActivePage(item.id)}
                  title={item.title}
                  className={`relative flex items-center gap-2.5 px-3 py-2.5 rounded-xl font-bold transition-all cursor-pointer shrink-0 lg:w-full text-right border ${
                    sidebarCollapsed ? 'lg:justify-center lg:px-2' : ''
                  }`}
                  style={{
                    backgroundColor: active ? item.soft : 'transparent',
                    borderColor: active ? item.color : 'transparent',
                    color: active ? item.color : t.textSecondary
                  }}
                >
                  {active && !sidebarCollapsed && (
                    <span
                      className="hidden lg:block absolute right-0 top-2 bottom-2 w-1 rounded-l-full"
                      style={{ backgroundColor: item.color }}
                    />
                  )}
                  <Icon size={18} className="shrink-0" />
                  {!sidebarCollapsed && (
                    <div className="min-w-0">
                      <div className="text-[13px] font-extrabold leading-tight truncate" style={{ color: active ? item.color : t.textPrimary }}>
                        {item.title}
                      </div>
                      <div className="text-[10px] font-semibold truncate mt-0.5" style={{ color: t.textMuted }}>
                        {item.sub}
                      </div>
                    </div>
                  )}
                </button>
              );
            })}
          </nav>
        </div>

        {/* Bottom Actions: Cloud Status + Upload + Theme */}
        <div className="p-3.5 border-t space-y-2" style={{ borderColor: t.cardBorder }}>
          {/* Storage Status Button */}
          <button
            onClick={() => setShowSupabaseModal(true)}
            title="إعدادات قاعدة البيانات السحابية (Supabase)"
            className={`w-full px-3 py-2 rounded-xl border text-xs font-extrabold flex items-center gap-2 cursor-pointer transition-colors ${
              sidebarCollapsed ? 'justify-center px-2' : 'justify-between'
            }`}
            style={{
              backgroundColor: storageStatus.mode === 'supabase' ? t.goodSoft : t.inputBg,
              borderColor: storageStatus.mode === 'supabase' ? t.good : t.cardBorder,
              color: storageStatus.mode === 'supabase' ? t.good : t.textSecondary
            }}
          >
            <span className="flex items-center gap-1.5 truncate">
              <Cloud size={15} className="shrink-0" />
              {!sidebarCollapsed && (
                <span className="truncate">
                  {storageStatus.mode === 'supabase' ? 'Supabase متصل' : 'ربط Supabase'}
                </span>
              )}
            </span>
            {!sidebarCollapsed && (
              <span
                className="w-2 h-2 rounded-full shrink-0"
                style={{ backgroundColor: storageStatus.mode === 'supabase' ? t.good : t.amber }}
              />
            )}
          </button>

          {/* Upload Sheets Shortcut */}
          <button
            onClick={() => setShowUploadModal(true)}
            title="رفع وتحديث الشيتات"
            className={`w-full px-3 py-2 rounded-xl text-xs font-extrabold flex items-center justify-center gap-1.5 cursor-pointer transition-opacity hover:opacity-90`}
            style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
          >
            <Upload size={15} className="shrink-0" />
            {!sidebarCollapsed && <span>رفع / تحديث الشيتات</span>}
          </button>

          {/* Refresh & Dark Mode */}
          <div className={`grid ${sidebarCollapsed ? 'grid-cols-1' : 'grid-cols-2'} gap-1.5`}>
            <button
              onClick={() => fetchPerformance(startDate, endDate, true)}
              disabled={loading}
              title="تحديث البيانات"
              className="py-2 px-2.5 rounded-xl border text-xs font-bold flex items-center justify-center gap-1.5 cursor-pointer"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textSecondary }}
            >
              <RefreshCw size={14} className={loading ? 'animate-spin' : ''} />
              {!sidebarCollapsed && <span>تحديث</span>}
            </button>
            <button
              onClick={() => setDarkMode((d) => !d)}
              title={darkMode ? 'الوضع النهاري' : 'الوضع الليلي'}
              className="py-2 px-2.5 rounded-xl border text-xs font-bold flex items-center justify-center gap-1.5 cursor-pointer"
              style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textSecondary }}
            >
              {darkMode ? <Sun size={14} /> : <Moon size={14} />}
              {!sidebarCollapsed && <span>{darkMode ? 'نهاري' : 'ليلي'}</span>}
            </button>
          </div>
        </div>
      </aside>

      {/* 2. Main Content Area */}
      <main className="flex-1 min-w-0 p-4 md:p-6 max-w-[1440px] w-full mx-auto space-y-5">
        {activePage === 'intelligence' && (
          <ProductIntelligencePage cloudDb={cloudDbState} theme={t} />
        )}

        {activePage === 'sources' && (
          <LeadSourcesPage cloudDb={cloudDbState} t={t} />
        )}

        {activePage === 'overview' && (
          <>
            {/* Compact Top Page Header */}
            <header className="flex flex-wrap items-center justify-between gap-3">
              <div>
                <h1 className="text-xl md:text-2xl font-black tracking-tight" style={{ color: t.textPrimary }}>
                  تارجت السيلز والتيمات
                </h1>
                <div className="flex flex-wrap items-center gap-2 mt-1 text-xs font-semibold" style={{ color: t.textMuted }}>
                  <span className="inline-flex items-center gap-1">
                    <Database size={13} style={{ color: t.accent }} />
                    {(dbSummary?.leads_count || 0).toLocaleString()} ليد
                  </span>
                  <span>•</span>
                  <span>{(dbSummary?.payment_total_count || 0).toLocaleString()} عملية دفع</span>
                  {dbSummary?.min_date && dbSummary?.max_date && (
                    <>
                      <span>•</span>
                      <span dir="ltr" className="font-mono text-[11px]">
                        {dbSummary.min_date} → {dbSummary.max_date}
                      </span>
                    </>
                  )}
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  onClick={() => setTooltipsEnabled((v) => !v)}
                  className="px-3 py-2 rounded-xl border text-xs font-bold flex items-center gap-1.5 cursor-pointer transition-colors"
                  style={{
                    backgroundColor: tooltipsEnabled ? t.accentSoft : t.cardBg,
                    borderColor: tooltipsEnabled ? t.accent : t.cardBorder,
                    color: tooltipsEnabled ? t.accent : t.textMuted
                  }}
                  title="تشغيل أو إيقاف الشرح التوضيحي عند الوقوف بالماوس"
                >
                  <HelpCircle size={14} />
                  <span>شرح الأرقام</span>
                </button>
                {(dbSummary?.payment_total_count || 0) > 0 && (
                  <button
                    onClick={handleDownloadUnmatchedExcel}
                    className="px-3 py-2 rounded-xl border text-xs font-bold flex items-center gap-1.5 cursor-pointer"
                    style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textSecondary }}
                  >
                    <Download size={14} />
                    <span>Unmatched</span>
                  </button>
                )}
                <button
                  onClick={() => setShowUploadModal(true)}
                  className="px-4 py-2 rounded-xl text-xs font-extrabold flex items-center gap-1.5 cursor-pointer shadow-xs"
                  style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
                >
                  <Upload size={14} />
                  <span>تحديث الشيتات</span>
                </button>
              </div>
            </header>

            {/* Clean Single-Row Sticky Filter Bar */}
            <section
              className="p-3.5 rounded-2xl border sticky top-3 z-10 backdrop-blur-md space-y-2.5"
              style={{
                backgroundColor: darkMode ? 'rgba(29,26,23,0.95)' : 'rgba(253,251,247,0.96)',
                borderColor: hasAnyActiveFilter ? t.accent : t.cardBorder,
                boxShadow: t.shadow
              }}
            >
              <div className="flex flex-wrap items-center gap-2.5">
                {/* 1. Business Month Dropdown */}
                <div className="flex items-center gap-1.5 min-w-[215px]">
                  <Calendar size={15} style={{ color: t.accent }} className="shrink-0" />
                  <select
                    value={selectedPeriodValue}
                    onChange={(e) => handlePeriodSelectChange(e.target.value)}
                    className="w-full px-3 py-2 rounded-xl border text-xs font-extrabold focus:outline-none cursor-pointer"
                    style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                  >
                    <option value="all">🌐 كل الفترات ({(dbSummary?.payment_total_count || 0).toLocaleString()} عملية)</option>
                    {(dbSummary?.available_months || []).map((m) => (
                      <option key={m.ym} value={m.ym}>
                        🎯 {m.label} ({m.count.toLocaleString()})
                      </option>
                    ))}
                    <option value="custom">📅 فترة مخصصة (تحديد تاريخين)...</option>
                  </select>
                </div>

                {/* Custom Date Inputs (Only visible when Custom is selected) */}
                {selectedPeriodValue === 'custom' && (
                  <div className="flex items-center gap-1.5">
                    <input
                      type="date"
                      value={startDate}
                      onChange={(e) => setStartDate(e.target.value)}
                      className="px-2.5 py-1.5 rounded-xl border text-xs font-bold focus:outline-none"
                      style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                    />
                    <span className="text-xs font-bold" style={{ color: t.textMuted }}>إلى</span>
                    <input
                      type="date"
                      value={endDate}
                      onChange={(e) => setEndDate(e.target.value)}
                      className="px-2.5 py-1.5 rounded-xl border text-xs font-bold focus:outline-none"
                      style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                    />
                  </div>
                )}

                {/* 2. New vs Renewal Segmented Control */}
                <div
                  className="p-1 rounded-xl border flex items-center gap-1"
                  style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}
                  {...tipProps(
                    'فلتر نوع الطالب (New vs Renewal)',
                    'يحدد أي اشتراكات تدخل في حساب التارجت والجدول والنقاط.',
                    'New = أول دفع للطالب تاريخياً داخل الفترة • Renewal = طالب دفع قبل بداية الفترة وجدد'
                  )}
                >
                  {[
                    { id: 'all', label: 'الكل', count: periodSummary?.all_matched_total_students || 0, bg: t.accent },
                    { id: 'new', label: '🟢 جديد (New)', count: periodSummary?.all_matched_new_students || 0, bg: t.good },
                    { id: 'renewal', label: '🔵 تجديد', count: periodSummary?.all_matched_renewal_students || 0, bg: t.teal }
                  ].map((opt) => {
                    const active = studentTypeFilter === opt.id;
                    return (
                      <button
                        key={opt.id}
                        type="button"
                        onClick={() => setStudentTypeFilter(opt.id)}
                        className="px-3 py-1.5 rounded-lg text-xs font-extrabold transition-all cursor-pointer flex items-center gap-1.5"
                        style={{
                          backgroundColor: active ? opt.bg : 'transparent',
                          color: active ? '#FDFBF7' : t.textSecondary
                        }}
                      >
                        <span>{opt.label}</span>
                        <span
                          className="text-[10px] px-1.5 py-0.2 rounded-md tabular-nums"
                          style={{
                            backgroundColor: active ? 'rgba(255,255,255,0.2)' : t.cardBg,
                            color: active ? '#FFFFFF' : t.textMuted
                          }}
                        >
                          {opt.count.toLocaleString()}
                        </span>
                      </button>
                    );
                  })}
                </div>

                {/* 3. Teams Dropdown + Manage Modal Trigger */}
                <div className="flex items-center gap-1.5 mr-auto">
                  <select
                    value={activeTeamId || 'all'}
                    onChange={(e) => handleTeamDropdownChange(e.target.value)}
                    className="px-3 py-2 rounded-xl border text-xs font-extrabold focus:outline-none cursor-pointer max-w-[200px]"
                    style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                  >
                    <option value="all">👥 كل السيلز ({data.length})</option>
                    {savedTeamsComparison.map((tm) => (
                      <option key={tm.id} value={tm.id}>
                        👥 {tm.name} ({tm.membersCount}) — {Math.round(tm.totalRev).toLocaleString()} ج
                      </option>
                    ))}
                  </select>

                  <button
                    type="button"
                    onClick={() => setShowTeamsModal(true)}
                    className="px-3 py-2 rounded-xl border text-xs font-extrabold flex items-center gap-1.5 cursor-pointer"
                    style={{
                      backgroundColor: selectedAgentIds.length > 0 ? t.accentSoft : t.cardBg,
                      borderColor: selectedAgentIds.length > 0 ? t.accent : t.cardBorder,
                      color: selectedAgentIds.length > 0 ? t.accent : t.textPrimary
                    }}
                  >
                    <Users size={14} />
                    <span>التيمات{selectedAgentIds.length > 0 ? ` (${selectedAgentIds.length})` : ''}</span>
                  </button>

                  {hasAnyActiveFilter && (
                    <button
                      type="button"
                      onClick={handleResetAllFilters}
                      className="p-2 rounded-xl border cursor-pointer"
                      style={{ backgroundColor: t.BerrySoft, borderColor: t.berry, color: t.berry }}
                      title="إعادة ضبط كل الفلاتر"
                    >
                      <RotateCcw size={14} />
                    </button>
                  )}
                </div>
              </div>

              {/* Whisper-Quiet Leaders Strip (Top New & Top Renewal with 1-click Magic Eye) */}
              {(periodSummary?.top_new_agent || periodSummary?.top_renewal_agent || studentTypeFilter !== 'all') && (
                <div
                  className="pt-2 border-t flex flex-wrap items-center justify-between gap-2 text-[11px]"
                  style={{ borderColor: t.cardBorder }}
                >
                  <div className="flex flex-wrap items-center gap-2">
                    {periodSummary?.top_new_agent && (
                      <button
                        type="button"
                        onClick={(e) => handleInspectAgent(periodSummary.top_new_agent.employeeId, e)}
                        className="px-2.5 py-1 rounded-lg border font-extrabold flex items-center gap-1.5 cursor-pointer transition-opacity hover:opacity-85"
                        style={{ backgroundColor: t.goodSoft, borderColor: t.good, color: t.good }}
                      >
                        <Eye size={12} />
                        <span>أعلى New:</span>
                        <span style={{ color: t.textPrimary }}>{periodSummary.top_new_agent.employeeName}</span>
                        <span className="tabular-nums">
                          ({periodSummary.top_new_agent.count} طالب • {Math.round(periodSummary.top_new_agent.revenue).toLocaleString()} ج)
                        </span>
                      </button>
                    )}
                    {periodSummary?.top_renewal_agent && (
                      <button
                        type="button"
                        onClick={(e) => handleInspectAgent(periodSummary.top_renewal_agent.employeeId, e)}
                        className="px-2.5 py-1 rounded-lg border font-extrabold flex items-center gap-1.5 cursor-pointer transition-opacity hover:opacity-85"
                        style={{ backgroundColor: t.tealSoft, borderColor: t.teal, color: t.teal }}
                      >
                        <Eye size={12} />
                        <span>أعلى Renewal:</span>
                        <span style={{ color: t.textPrimary }}>{periodSummary.top_renewal_agent.employeeName}</span>
                        <span className="tabular-nums">
                          ({periodSummary.top_renewal_agent.count} طالب • {Math.round(periodSummary.top_renewal_agent.revenue).toLocaleString()} ج)
                        </span>
                      </button>
                    )}
                  </div>

                  {studentTypeFilter !== 'all' && (
                    <span
                      className="font-extrabold px-2.5 py-1 rounded-lg"
                      style={{
                        backgroundColor: studentTypeFilter === 'new' ? t.goodSoft : t.tealSoft,
                        color: studentTypeFilter === 'new' ? t.good : t.teal
                      }}
                    >
                      {studentTypeFilter === 'new'
                        ? '🟢 التارجت محسوب على طلاب New فقط'
                        : '🔵 التارجت محسوب على طلاب التجديد (Renewal) فقط'}
                    </span>
                  )}
                </div>
              )}
            </section>

            {/* Error Banner */}
            {error && (
              <div
                className="p-3.5 rounded-2xl border flex items-center justify-between gap-2 text-xs font-bold"
                style={{ backgroundColor: t.BerrySoft, borderColor: t.berry, color: t.berry }}
              >
                <span className="flex items-center gap-2">
                  <AlertCircle size={16} />
                  {error}
                </span>
                <button onClick={() => setError('')} className="cursor-pointer">
                  <X size={14} />
                </button>
              </div>
            )}

            {/* Empty State Onboarding */}
            {data.length === 0 && !loading && (
              <section
                className="p-10 rounded-3xl border text-center space-y-4 max-w-2xl mx-auto my-8"
                style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
              >
                <div
                  className="w-16 h-16 rounded-2xl mx-auto flex items-center justify-center"
                  style={{ backgroundColor: t.accentSoft, color: t.accent }}
                >
                  <Database size={32} />
                </div>
                <div className="space-y-1">
                  <h2 className="text-xl font-black" style={{ color: t.textPrimary }}>
                    جاهز تبدأ شغل؟ ارفع شيتاتك في خطوة واحدة
                  </h2>
                  <p className="text-sm font-medium max-w-md mx-auto" style={{ color: t.textSecondary }}>
                    ارفع شيت الليدز (CRM Leads) وشيت الاشتراكات (Subscriptions.xlsx — شيت orders) عشان السيستم يحسب التارجت، الـ New vs Renewal، وتحليل الباقات تلقائياً.
                  </p>
                </div>
                <div className="flex flex-wrap items-center justify-center gap-3 pt-2">
                  <button
                    onClick={() => setShowUploadModal(true)}
                    className="px-6 py-3 rounded-2xl text-sm font-extrabold flex items-center gap-2 cursor-pointer shadow-sm"
                    style={{ backgroundColor: t.accent, color: '#FDFBF7' }}
                  >
                    <Upload size={18} />
                    <span>رفع شيت الليدز والاشتراكات</span>
                  </button>
                  <button
                    onClick={() => setShowSupabaseModal(true)}
                    className="px-5 py-3 rounded-2xl text-sm font-extrabold border flex items-center gap-2 cursor-pointer"
                    style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                  >
                    <Cloud size={18} style={{ color: t.good }} />
                    <span>ربط داتابيز Supabase</span>
                  </button>
                </div>
              </section>
            )}

            {/* Loaded Analytics View */}
            {data.length > 0 && (
              <>
                {/* 4 Focused, Scannable KPI Cards */}
                <section className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
                  {/* KPI 1: Total Revenue & Points */}
                  <div
                    className="p-5 rounded-2xl border flex flex-col justify-between transition-all"
                    style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
                    {...tipProps(
                      'إجمالي التارجت والنقاط',
                      'إجمالي الإيراد المطابق لفريق السيلز (بعد تطبيق فلتر الفترة ونوع الطالب والتيم) والنقاط المكافئة له.',
                      'النقاط = إجمالي الإيراد ÷ 250'
                    )}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-extrabold" style={{ color: t.textSecondary }}>
                        {isTeamMode ? `تارجت ${newTeamName || 'المحددين'} (${selectedRows.length})` : 'إجمالي تارجت المبيعات'}
                      </span>
                      <span className="p-2 rounded-xl" style={{ backgroundColor: t.goodSoft, color: t.good }}>
                        <DollarSign size={17} />
                      </span>
                    </div>
                    <div className="mt-3 flex items-baseline justify-between gap-2">
                      <div className="text-2xl md:text-3xl font-black tabular-nums tracking-tight" style={{ color: t.textPrimary }}>
                        {Math.round(dispTotalRev).toLocaleString()}
                        <span className="text-xs font-bold mr-1" style={{ color: t.textMuted }}>ج</span>
                      </div>
                      <span
                        className="px-2.5 py-1 rounded-lg text-xs font-extrabold tabular-nums"
                        style={{ backgroundColor: t.amberSoft, color: t.amber }}
                      >
                        {dispPoints.toLocaleString()} نقطة
                      </span>
                    </div>
                    <div
                      className="mt-3.5 pt-2.5 border-t flex items-center justify-between text-[11px] font-bold"
                      style={{ borderColor: t.cardBorder, color: t.textMuted }}
                    >
                      {isTeamMode ? (
                        <>
                          <span>إجمالي كل السيلز: {Math.round(totalRevenue).toLocaleString()} ج</span>
                          <span style={{ color: t.good }}>
                            حصة التيم: {totalRevenue > 0 ? `${Math.round((dispTotalRev / totalRevenue) * 100)}%` : '0%'}
                          </span>
                        </>
                      ) : (
                        <>
                          <span>إجمالي البايمنت: {Math.round(periodSummary?.total_raw_revenue || 0).toLocaleString()} ج</span>
                          <span style={{ color: t.good }}>
                            مطابق: {periodSummary?.total_raw_revenue ? `${Math.round((totalRevenue / periodSummary.total_raw_revenue) * 100)}%` : '0%'}
                          </span>
                        </>
                      )}
                    </div>
                  </div>

                  {/* KPI 2: Orders & Channels (Fawry vs Vodafone) */}
                  <div
                    className="p-5 rounded-2xl border flex flex-col justify-between transition-all"
                    style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
                    {...tipProps(
                      'الاشتراكات وتوزيع القنوات',
                      'إجمالي عدد الاشتراكات المطابقة موزعة بين فوري وفودافون كاش (شامل ربط الـ 3 مراحل).',
                      'Direct Student Phone ➔ Payment Phone ➔ Unique Parent Phone'
                    )}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-extrabold" style={{ color: t.textSecondary }}>
                        الاشتراكات (فوري / فودافون)
                      </span>
                      <span className="p-2 rounded-xl" style={{ backgroundColor: t.amberSoft, color: t.amber }}>
                        <TrendingUp size={17} />
                      </span>
                    </div>
                    <div className="mt-3 flex items-baseline justify-between gap-2">
                      <div className="text-2xl md:text-3xl font-black tabular-nums tracking-tight" style={{ color: t.textPrimary }}>
                        {dispTotalOrd.toLocaleString()}
                        <span className="text-xs font-bold mr-1" style={{ color: t.textMuted }}>اشتراك</span>
                      </div>
                      <span className="text-[11px] font-bold tabular-nums" style={{ color: t.textMuted }}>
                        {isTeamMode ? `CR: ${teamStats.convRate}%` : `من ${(periodSummary?.total_raw_orders || 0).toLocaleString()}`}
                      </span>
                    </div>
                    <div className="mt-3 space-y-1.5">
                      <div className="w-full h-1.5 rounded-full overflow-hidden flex" style={{ backgroundColor: t.inputBg }}>
                        <div style={{ width: `${fawryOrdPct}%`, backgroundColor: t.amber }} />
                        <div style={{ width: `${100 - fawryOrdPct}%`, backgroundColor: t.teal }} />
                      </div>
                      <div className="flex items-center justify-between text-[11px] font-bold tabular-nums">
                        <span style={{ color: t.amber }}>فوري: {dispFawryOrd} ({Math.round(dispFawryRev).toLocaleString()} ج)</span>
                        <span style={{ color: t.teal }}>فودافون: {dispVodaOrd} ({Math.round(dispVodaRev).toLocaleString()} ج)</span>
                      </div>
                    </div>
                  </div>

                  {/* KPI 3: New vs Renewal Split (Clickable Quick Filter!) */}
                  <div
                    className="p-5 rounded-2xl border flex flex-col justify-between transition-all"
                    style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
                    {...tipProps(
                      'توزيع الطلاب: جديد (New) مقابل تجديد (Renewal)',
                      'اضغط على New أو Renewal لتصفية التارجت بالكامل على هذا النوع فوراً.',
                      'جديد = أول اشتراك له في الفترة • تجديد = اشترك قبل بداية الفترة'
                    )}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-extrabold" style={{ color: t.textSecondary }}>
                        الطلاب: جديد (New) vs تجديد
                      </span>
                      <span className="text-[11px] font-extrabold tabular-nums" style={{ color: t.textMuted }}>
                        {dispStuDenom.toLocaleString()} طالب
                      </span>
                    </div>
                    <div className="mt-2.5 grid grid-cols-2 gap-2">
                      <button
                        type="button"
                        onClick={() => setStudentTypeFilter((prev) => (prev === 'new' ? 'all' : 'new'))}
                        className="p-2 rounded-xl border text-right cursor-pointer transition-all"
                        style={{
                          backgroundColor: studentTypeFilter === 'new' ? t.goodSoft : t.altRowBg,
                          borderColor: studentTypeFilter === 'new' ? t.good : t.cardBorder
                        }}
                      >
                        <div className="text-[10px] font-extrabold" style={{ color: t.good }}>🟢 جديد ({dispNewPct}%)</div>
                        <div className="text-lg font-black tabular-nums leading-tight" style={{ color: t.textPrimary }}>
                          {dispNewStu.toLocaleString()}
                        </div>
                        <div className="text-[10px] font-bold tabular-nums" style={{ color: t.textMuted }}>
                          {Math.round(dispNewRev).toLocaleString()} ج
                        </div>
                      </button>

                      <button
                        type="button"
                        onClick={() => setStudentTypeFilter((prev) => (prev === 'renewal' ? 'all' : 'renewal'))}
                        className="p-2 rounded-xl border text-right cursor-pointer transition-all"
                        style={{
                          backgroundColor: studentTypeFilter === 'renewal' ? t.tealSoft : t.altRowBg,
                          borderColor: studentTypeFilter === 'renewal' ? t.teal : t.cardBorder
                        }}
                      >
                        <div className="text-[10px] font-extrabold" style={{ color: t.teal }}>🔵 تجديد ({dispRenPct}%)</div>
                        <div className="text-lg font-black tabular-nums leading-tight" style={{ color: t.textPrimary }}>
                          {dispRenStu.toLocaleString()}
                        </div>
                        <div className="text-[10px] font-bold tabular-nums" style={{ color: t.textMuted }}>
                          {Math.round(dispRenRev).toLocaleString()} ج
                        </div>
                      </button>
                    </div>
                    <div className="mt-2.5 w-full h-1.5 rounded-full overflow-hidden flex" style={{ backgroundColor: t.inputBg }}>
                      <div style={{ width: `${dispNewPct}%`, backgroundColor: t.good }} />
                      <div style={{ width: `${dispRenPct}%`, backgroundColor: t.teal }} />
                    </div>
                  </div>

                  {/* KPI 4: Top Performer with Quick Magic Eye */}
                  <div
                    className="p-5 rounded-2xl border flex flex-col justify-between transition-all"
                    style={{ backgroundColor: t.cardBg, borderColor: t.accent, boxShadow: t.shadow }}
                    {...tipProps(
                      'الأعلى أداءً في الفترة',
                      'أعلى موظف سيلز تحقيقاً للإيراد بناءً على الفلاتر المفعّلة حالياً. اضغط على زر العين لفحص تفاصيله.',
                      ''
                    )}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-extrabold" style={{ color: t.accent }}>
                        🏆 الأعلى أداءً {isTeamMode ? '(في التيم)' : '(في الفترة)'}
                      </span>
                      {dispTopAgent?.employeeId && (
                        <button
                          onClick={(e) => handleInspectAgent(dispTopAgent.employeeId, e)}
                          className="px-2.5 py-1 rounded-lg text-[11px] font-extrabold flex items-center gap-1 cursor-pointer"
                          style={{ backgroundColor: t.accentSoft, color: t.accent }}
                        >
                          <Eye size={13} />
                          <span>فحص</span>
                        </button>
                      )}
                    </div>
                    <div className="mt-2.5 min-w-0">
                      <div className="text-lg font-black truncate" style={{ color: t.textPrimary }}>
                        {dispTopAgent?.employeeName || '-'}
                      </div>
                      <div className="text-xs font-extrabold tabular-nums mt-0.5" style={{ color: t.good }}>
                        {Math.round(dispTopAgent?.Total_Revenue || 0).toLocaleString()} ج{' '}
                        <span className="text-[11px] font-bold" style={{ color: t.textMuted }}>
                          ({dispTopAgent?.Points || 0} نقطة)
                        </span>
                      </div>
                    </div>
                    <div
                      className="mt-3 pt-2.5 border-t flex items-center justify-between text-[11px] font-bold tabular-nums"
                      style={{ borderColor: t.cardBorder, color: t.textSecondary }}
                    >
                      <span className="flex items-center gap-2">
                        <span style={{ color: t.good }}>🟢 {dispTopAgent?.New_Students || 0} جديد</span>
                        <span style={{ color: t.teal }}>🔵 {dispTopAgent?.Renewal_Students || 0} تجديد</span>
                      </span>
                      <span style={{ color: t.accent }}>CR: {dispTopAgent?.Conversion_Rate || 0}%</span>
                    </div>
                  </div>
                </section>

                {/* Active Team Selection Banner (when 1+ reps selected) */}
                {isTeamMode && (
                  <section
                    className="px-4 py-3 rounded-2xl border flex flex-wrap items-center justify-between gap-3"
                    style={{ backgroundColor: t.appliedBg, borderColor: t.accent }}
                  >
                    <div className="flex flex-wrap items-center gap-3 text-xs font-extrabold">
                      <span style={{ color: t.accent }}>
                        👥 {newTeamName || 'مجموعة محددة'} ({selectedRows.length} سيلز):
                      </span>
                      <span className="tabular-nums" style={{ color: t.good }}>
                        {Math.round(teamStats.totalRev).toLocaleString()} ج
                      </span>
                      <span className="tabular-nums" style={{ color: t.amber }}>
                        {teamStats.points} نقطة
                      </span>
                      <span className="tabular-nums" style={{ color: t.textSecondary }}>
                        🟢 {teamStats.newStudents} New ({teamStats.newPct}%) • 🔵 {teamStats.renewalStudents} Ren ({teamStats.renewalPct}%)
                      </span>
                    </div>
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        onClick={() => setFilterTableByTeam((p) => !p)}
                        className="px-3 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer"
                        style={{
                          backgroundColor: filterTableByTeam ? t.accent : t.cardBg,
                          borderColor: t.accent,
                          color: filterTableByTeam ? '#FDFBF7' : t.accent
                        }}
                      >
                        {filterTableByTeam ? `إظهار الكل (${data.length})` : `عرض الـ ${selectedRows.length} فقط`}
                      </button>
                      <button
                        onClick={() => setShowTeamsModal(true)}
                        className="px-3 py-1.5 rounded-xl text-xs font-extrabold cursor-pointer"
                        style={{ backgroundColor: t.good, color: '#FDFBF7' }}
                      >
                        حفظ / تعديل التيم
                      </button>
                      <button
                        onClick={() =>
                          exportRowsToExcel(
                            selectedRows,
                            `Team_${(newTeamName || 'Selected').replace(/\s+/g, '_')}`,
                            newTeamName || 'Selected Team'
                          )
                        }
                        className="px-3 py-1.5 rounded-xl text-xs font-extrabold border cursor-pointer flex items-center gap-1"
                        style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, color: t.textPrimary }}
                      >
                        <Download size={13} />
                        <span>Excel التيم</span>
                      </button>
                      <button
                        onClick={() => {
                          setSelectedAgentIds([]);
                          setActiveTeamId(null);
                          setNewTeamName('');
                          setFilterTableByTeam(false);
                        }}
                        className="px-2.5 py-1.5 rounded-xl text-xs font-bold cursor-pointer"
                        style={{ color: t.berry }}
                      >
                        إلغاء
                      </button>
                    </div>
                  </section>
                )}

                {/* Main Sales Performance Leaderboard Table (Immediately Visible!) */}
                <section
                  className="rounded-3xl border overflow-hidden"
                  style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
                >
                  {/* Table Toolbar */}
                  <div className="p-4 md:px-5 border-b flex flex-wrap items-center justify-between gap-3" style={{ borderColor: t.cardBorder }}>
                    <div className="flex flex-wrap items-center gap-2">
                      <h2 className="text-base font-black" style={{ color: t.textPrimary }}>
                        ترتيب موظفي السيلز ({tableRowsToRender.length})
                      </h2>
                      <div className="flex flex-wrap items-center gap-1">
                        {[
                          { id: 'revenue', label: '💰 التارجت', bg: t.accent },
                          { id: 'new_students', label: '🟢 الأكثر New', bg: t.good },
                          { id: 'renewal_students', label: '🔵 الأكثر Renewal', bg: t.teal }
                        ].map((s) => {
                          const active = tableSortBy === s.id;
                          return (
                            <button
                              key={s.id}
                              onClick={() => setTableSortBy(s.id)}
                              className="px-2.5 py-1 rounded-lg text-[11px] font-extrabold border cursor-pointer transition-all"
                              style={{
                                backgroundColor: active ? s.bg : t.inputBg,
                                borderColor: active ? s.bg : t.cardBorder,
                                color: active ? '#FDFBF7' : t.textSecondary
                              }}
                            >
                              {s.label}
                            </button>
                          );
                        })}
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center gap-2 w-full md:w-auto">
                      <div className="relative flex-1 md:w-60">
                        <Search size={15} className="absolute right-3 top-1/2 -translate-y-1/2" style={{ color: t.textMuted }} />
                        <input
                          type="text"
                          placeholder="ابحث باسم السيلز أو الكود..."
                          value={searchQuery}
                          onChange={(e) => setSearchQuery(e.target.value)}
                          className="w-full pr-9 pl-3 py-2 rounded-xl border text-xs font-semibold focus:outline-none"
                          style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder, color: t.textPrimary }}
                        />
                      </div>

                      <button
                        onClick={() => setShowChart((v) => !v)}
                        className="px-3 py-2 rounded-xl border text-xs font-extrabold flex items-center gap-1.5 cursor-pointer"
                        style={{
                          backgroundColor: showChart ? t.accentSoft : t.inputBg,
                          borderColor: showChart ? t.accent : t.cardBorder,
                          color: showChart ? t.accent : t.textSecondary
                        }}
                      >
                        <BarChart3 size={14} />
                        <span>الرسم البياني</span>
                      </button>

                      <button
                        onClick={() => exportRowsToExcel(filteredData, 'Sales_Team_Performance', 'All Sales Agents')}
                        className="px-3.5 py-2 rounded-xl text-xs font-extrabold flex items-center gap-1.5 cursor-pointer"
                        style={{ backgroundColor: t.good, color: '#FDFBF7' }}
                      >
                        <Download size={14} />
                        <span>Excel</span>
                      </button>
                    </div>
                  </div>

                  {/* Clean, Airy RTL Table */}
                  <div className="overflow-x-auto max-h-[580px]">
                    <table className="w-full text-right border-collapse">
                      <thead
                        className="text-xs sticky top-0 z-10"
                        style={{ backgroundColor: t.tableHeaderBg, color: t.tableHeaderText }}
                      >
                        <tr>
                          <th className="py-3.5 px-3 text-center w-10">تيم</th>
                          <th className="py-3.5 px-3 w-12">#</th>
                          <th className="py-3.5 px-4">موظف السيلز</th>
                          <th className="py-3.5 px-3">الليدز</th>
                          <th
                            className="py-3.5 px-4 min-w-[205px] cursor-pointer select-none"
                            onClick={() =>
                              setTableSortBy((prev) => (prev === 'new_students' ? 'renewal_students' : 'new_students'))
                            }
                            {...tipProps(
                              'توزيع New vs Renewal لكل سيلز',
                              'عدد ونسبة الطلاب الجدد (أخضر) مقابل طلاب التجديد (أزرق). اضغط للترتيب.',
                              'النسبة = طلاب النوع ÷ إجمالي طلاب السيلز'
                            )}
                          >
                            <span className="inline-flex items-center gap-1">
                              New vs Renewal (الطلاب)
                              <ArrowUpDown size={12} className="opacity-70" />
                            </span>
                          </th>
                          <th
                            className="py-3.5 px-3 cursor-pointer select-none"
                            onClick={() => setTableSortBy('orders')}
                          >
                            <span className="inline-flex items-center gap-1">
                              الأوردرات
                              <ArrowUpDown size={12} className="opacity-70" />
                            </span>
                          </th>
                          <th
                            className="py-3.5 px-4 cursor-pointer select-none"
                            onClick={() => setTableSortBy('revenue')}
                          >
                            <span className="inline-flex items-center gap-1">
                              الإيراد (التارجت)
                              <ArrowUpDown size={12} className="opacity-70" />
                            </span>
                          </th>
                          <th
                            className="py-3.5 px-3 cursor-pointer select-none"
                            onClick={() => setTableSortBy('points')}
                          >
                            <span className="inline-flex items-center gap-1">
                              النقاط
                              <ArrowUpDown size={12} className="opacity-70" />
                            </span>
                          </th>
                          <th
                            className="py-3.5 px-3 cursor-pointer select-none"
                            onClick={() => setTableSortBy('conv')}
                          >
                            <span className="inline-flex items-center gap-1">
                              التحويل
                              <ArrowUpDown size={12} className="opacity-70" />
                            </span>
                          </th>
                        </tr>
                      </thead>
                      <tbody className="text-sm">
                        {tableRowsToRender.map((row, i) => {
                          const checked = selectedSet.has(row.employeeId);
                          const gRank = globalRankMap.get(row.employeeId) || i + 1;
                          const displayRank = tableSortBy === 'revenue' ? gRank : i + 1;
                          const medal = displayRank === 1 ? '🥇' : displayRank === 2 ? '🥈' : displayRank === 3 ? '🥉' : '';
                          const newStu = row.New_Students || 0;
                          const renStu = row.Renewal_Students || 0;
                          const newPct = Math.round(row.New_Pct || 0);
                          const renPct = Math.round(row.Renewal_Pct || 0);
                          const rescuedOrd = (row.Payment_Orders || 0) + (row.Parent_Orders || 0);

                          return (
                            <tr
                              key={row.employeeId || i}
                              onClick={() => toggleAgentSelection(row.employeeId)}
                              className="border-b transition-colors cursor-pointer"
                              style={{
                                backgroundColor: checked ? t.appliedBg : i % 2 === 1 ? t.altRowBg : t.cardBg,
                                borderColor: t.cardBorder,
                                color: t.textSecondary
                              }}
                            >
                              <td className="py-3 px-3 text-center">
                                {checked ? (
                                  <CheckSquare size={17} style={{ color: t.accent }} className="mx-auto" />
                                ) : (
                                  <Square size={17} style={{ color: t.textMuted }} className="mx-auto opacity-60" />
                                )}
                              </td>

                              <td className="py-3 px-3 font-extrabold tabular-nums text-xs" style={{ color: t.textMuted }}>
                                {medal ? <span className="text-base">{medal}</span> : `#${displayRank}`}
                              </td>

                              <td className="py-3 px-4">
                                <div className="flex items-center justify-between gap-2.5 min-w-[200px]">
                                  <div className="min-w-0">
                                    <div className="font-extrabold text-sm truncate" style={{ color: t.textPrimary }}>
                                      {row.employeeName || row.employeeId}
                                    </div>
                                    <div className="text-[10px] font-mono truncate" style={{ color: t.textMuted }}>
                                      {row.employeeId}
                                    </div>
                                  </div>
                                  <button
                                    onClick={(e) => handleInspectAgent(row.employeeId, e)}
                                    title="اضغط لعرض تحليل السيلز الكامل (New vs Renewal + الباقات + الطلاب)"
                                    className="px-2.5 py-1.5 rounded-xl border text-[11px] font-extrabold flex items-center gap-1 cursor-pointer shrink-0 transition-transform hover:scale-105"
                                    style={{
                                      backgroundColor: t.accentSoft,
                                      borderColor: t.accent,
                                      color: t.accent
                                    }}
                                  >
                                    <Eye size={13} />
                                    <span>فحص</span>
                                  </button>
                                </div>
                              </td>

                              <td className="py-3 px-3 font-bold tabular-nums">{row.Total_Leads.toLocaleString()}</td>

                              <td className="py-3 px-4">
                                <div className="space-y-1 min-w-[180px]">
                                  <div className="flex items-center justify-between text-[11px] font-extrabold tabular-nums">
                                    <span style={{ color: t.good }}>🟢 {newStu} ({newPct}%)</span>
                                    <span style={{ color: t.teal }}>🔵 {renStu} ({renPct}%)</span>
                                  </div>
                                  <div className="w-full h-2 rounded-full overflow-hidden flex" style={{ backgroundColor: t.inputBg }}>
                                    <div style={{ width: `${newPct}%`, backgroundColor: t.good }} />
                                    <div style={{ width: `${renPct}%`, backgroundColor: t.teal }} />
                                  </div>
                                  <div className="flex items-center justify-between text-[10px] font-semibold tabular-nums" style={{ color: t.textMuted }}>
                                    <span>{Math.round(row.New_Revenue || 0).toLocaleString()} ج</span>
                                    <span>{Math.round(row.Renewal_Revenue || 0).toLocaleString()} ج</span>
                                  </div>
                                </div>
                              </td>

                              <td className="py-3 px-3">
                                <div className="font-extrabold tabular-nums" style={{ color: t.textPrimary }}>
                                  {row.Total_Orders.toLocaleString()}
                                </div>
                                <div className="text-[10px] font-semibold tabular-nums whitespace-nowrap" style={{ color: t.textMuted }}>
                                  <span style={{ color: t.amber }}>فوري {row.Fawry_Orders}</span> •{' '}
                                  <span style={{ color: t.teal }}>فودافون {row.Vodafone_Orders}</span>
                                </div>
                              </td>

                              <td className="py-3 px-4">
                                <div className="font-black text-base tabular-nums whitespace-nowrap" style={{ color: t.good }}>
                                  {Math.round(row.Total_Revenue).toLocaleString()} ج
                                </div>
                                {rescuedOrd > 0 && (
                                  <div className="text-[10px] font-bold" style={{ color: t.accent }}>
                                    +{rescuedOrd} عبر Pay/Parent
                                  </div>
                                )}
                              </td>

                              <td className="py-3 px-3 font-extrabold tabular-nums" style={{ color: t.amber }}>
                                {row.Points}
                              </td>

                              <td className="py-3 px-3">
                                <span
                                  className="px-2.5 py-1 rounded-full text-xs font-extrabold tabular-nums inline-block"
                                  style={{
                                    backgroundColor: row.Conversion_Rate >= 10 ? t.goodSoft : t.neutralSoft,
                                    color: row.Conversion_Rate >= 10 ? t.good : t.neutral
                                  }}
                                >
                                  {row.Conversion_Rate}%
                                </span>
                              </td>
                            </tr>
                          );
                        })}

                        {/* Team Combined TOTAL Row */}
                        {isTeamMode && (
                          <tr
                            className="font-black border-t-2"
                            style={{ backgroundColor: t.appliedBg, borderColor: t.accent, color: t.textPrimary }}
                          >
                            <td className="py-3.5 px-3 text-center text-xs" style={{ color: t.accent }}>TOTAL</td>
                            <td className="py-3.5 px-3">-</td>
                            <td className="py-3.5 px-4 text-sm">
                              إجمالي {newTeamName || 'المحددين'} ({teamStats.agentsCount} سيلز)
                            </td>
                            <td className="py-3.5 px-3 tabular-nums">{teamStats.leads.toLocaleString()}</td>
                            <td className="py-3.5 px-4 text-xs tabular-nums">
                              <span style={{ color: t.good }}>🟢 {teamStats.newStudents} ({teamStats.newPct}%)</span>
                              {' • '}
                              <span style={{ color: t.teal }}>🔵 {teamStats.renewalStudents} ({teamStats.renewalPct}%)</span>
                            </td>
                            <td className="py-3.5 px-3 tabular-nums">{teamStats.totalOrders.toLocaleString()}</td>
                            <td className="py-3.5 px-4 tabular-nums" style={{ color: t.good }}>
                              {Math.round(teamStats.totalRev).toLocaleString()} ج
                            </td>
                            <td className="py-3.5 px-3 tabular-nums" style={{ color: t.amber }}>
                              {teamStats.points}
                            </td>
                            <td className="py-3.5 px-3 tabular-nums" style={{ color: t.good }}>
                              {teamStats.convRate}%
                            </td>
                          </tr>
                        )}
                      </tbody>
                    </table>
                  </div>
                </section>

                {/* Interactive Revenue Comparison Chart */}
                {showChart && (
                  <section
                    className="p-5 rounded-3xl border"
                    style={{ backgroundColor: t.cardBg, borderColor: t.cardBorder, boxShadow: t.shadow }}
                  >
                    <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
                      <div>
                        <h3 className="text-base font-black" style={{ color: t.textPrimary }}>
                          {chartViewMode === 'student_type'
                            ? 'مقارنة إيراد الطلاب الجدد (New) مقابل التجديد (Renewal)'
                            : 'مقارنة إيراد فوري مقابل فودافون كاش'}
                        </h3>
                        <p className="text-xs" style={{ color: t.textMuted }}>
                          {isTeamMode ? `${selectedRows.length} موظف محدد` : 'أعلى 20 موظف سيلز حسب الترتيب الحالي'}
                        </p>
                      </div>

                      <div className="p-1 rounded-xl border flex items-center gap-1" style={{ backgroundColor: t.inputBg, borderColor: t.cardBorder }}>
                        <button
                          type="button"
                          onClick={() => setChartViewMode('student_type')}
                          className="px-3 py-1.5 rounded-lg text-xs font-extrabold cursor-pointer"
                          style={{
                            backgroundColor: chartViewMode === 'student_type' ? t.good : 'transparent',
                            color: chartViewMode === 'student_type' ? '#FDFBF7' : t.textSecondary
                          }}
                        >
                          🟢 New vs 🔵 Renewal
                        </button>
                        <button
                          type="button"
                          onClick={() => setChartViewMode('channel')}
                          className="px-3 py-1.5 rounded-lg text-xs font-extrabold cursor-pointer"
                          style={{
                            backgroundColor: chartViewMode === 'channel' ? t.accent : 'transparent',
                            color: chartViewMode === 'channel' ? '#FDFBF7' : t.textSecondary
                          }}
                        >
                          فوري vs فودافون
                        </button>
                      </div>
                    </div>

                    <div className="h-72 w-full" dir="ltr">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart
                          data={isTeamMode ? selectedRows : filteredData.slice(0, 20)}
                          margin={{ top: 8, right: 16, left: 16, bottom: 20 }}
                        >
                          <CartesianGrid strokeDasharray="3 3" vertical={false} stroke={t.gridline} />
                          <XAxis
                            dataKey="employeeName"
                            stroke={t.textMuted}
                            fontSize={11}
                            angle={-20}
                            textAnchor="end"
                            height={52}
                          />
                          <YAxis stroke={t.textMuted} fontSize={11} />
                          <Tooltip
                            contentStyle={{
                              backgroundColor: t.cardBg,
                              borderColor: t.cardBorder,
                              borderRadius: '14px',
                              color: t.textPrimary,
                              boxShadow: t.shadow
                            }}
                            cursor={{ fill: t.altRowBg }}
                          />
                          <Legend wrapperStyle={{ paddingTop: '8px', fontSize: '12px' }} />
                          {chartViewMode === 'student_type' ? (
                            <>
                              <Bar dataKey="New_Revenue" stackId="a" name="إيراد جديد (New)" fill={t.good} radius={[0, 0, 0, 0]} />
                              <Bar dataKey="Renewal_Revenue" stackId="a" name="إيراد تجديد (Renewal)" fill={t.teal} radius={[6, 6, 0, 0]} />
                            </>
                          ) : (
                            <>
                              <Bar dataKey="Fawry_Revenue" stackId="a" name="فوري" fill={t.amber} radius={[0, 0, 0, 0]} />
                              <Bar dataKey="Vodafone_Revenue" stackId="a" name="فودافون كاش" fill={t.accent} radius={[6, 6, 0, 0]} />
                            </>
                          )}
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  </section>
                )}
              </>
            )}
          </>
        )}
      </main>

      {/* Floating Hover Tooltip Card */}
      {hoverInfo && tooltipsEnabled && (
        <div
          className="fixed z-50 pointer-events-none w-[310px] p-3.5 rounded-2xl border shadow-xl text-right"
          style={{
            left: `${hoverInfo.x}px`,
            top: `${hoverInfo.y}px`,
            transform: hoverInfo.showBelow ? 'translate(-50%, 0)' : 'translate(-50%, -100%)',
            backgroundColor: t.cardBg,
            borderColor: t.accent,
            color: t.textPrimary
          }}
          dir="rtl"
        >
          <div className="text-xs font-black mb-1" style={{ color: t.accent }}>
            {hoverInfo.title}
          </div>
          <p className="text-[11px] font-semibold leading-relaxed" style={{ color: t.textSecondary }}>
            {hoverInfo.desc}
          </p>
          {hoverInfo.formula && (
            <div
              className="mt-2 px-2.5 py-1.5 rounded-lg text-[10px] font-bold"
              style={{ backgroundColor: t.inputBg, color: t.textPrimary }}
            >
              📐 {hoverInfo.formula}
            </div>
          )}
        </div>
      )}

      {/* Modals */}
      {inspectedAgent && (
        <AgentInspectorModal
          key={`${inspectedAgent.employeeId}_${studentTypeFilter}`}
          inspectedAgent={inspectedAgent}
          t={t}
          startDate={startDate}
          endDate={endDate}
          initialStudentTypeFilter={studentTypeFilter}
          onClose={() => setInspectedAgent(null)}
          onExportExcel={handleExportInspectedAgentExcel}
        />
      )}

      <DataUploadModal
        open={showUploadModal}
        onClose={() => setShowUploadModal(false)}
        t={t}
        dbSummary={dbSummary}
        files={files}
        paymentMode={paymentMode}
        setPaymentMode={setPaymentMode}
        onFileChange={handleFileChange}
        onUploadAndSave={handleUploadAndSave}
        onClearTable={handleClearTable}
        onDownloadUnmatched={handleDownloadUnmatchedExcel}
        uploading={uploading}
        uploadReport={uploadReport}
        storageStatus={storageStatus}
      />

      <TeamsModal
        open={showTeamsModal}
        onClose={() => setShowTeamsModal(false)}
        t={t}
        data={data}
        globalRankMap={globalRankMap}
        savedTeamsComparison={savedTeamsComparison}
        activeTeamId={activeTeamId}
        selectedAgentIds={selectedAgentIds}
        setSelectedAgentIds={setSelectedAgentIds}
        newTeamName={newTeamName}
        setNewTeamName={setNewTeamName}
        savingTeams={savingTeams}
        teamFeedback={teamFeedback}
        onSelectTeam={handleSelectTeam}
        onCreateNewTeam={handleCreateNewTeam}
        onUpdateCurrentTeam={handleUpdateCurrentTeam}
        onDeleteTeam={handleDeleteTeam}
        onClearSelection={() => {
          setSelectedAgentIds([]);
          setActiveTeamId(null);
          setNewTeamName('');
          setFilterTableByTeam(false);
        }}
      />

      <SupabaseModal
        open={showSupabaseModal}
        onClose={() => setShowSupabaseModal(false)}
        t={t}
        cloudDb={cloudDbState}
        onConnected={() => fetchPerformance(startDate, endDate, true)}
      />
    </div>
  );
}

export default App;
