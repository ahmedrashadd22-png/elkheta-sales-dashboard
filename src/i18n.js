// Bilingual Arabic (default, RTL) / English (LTR) helpers for Elkheta Sales Dashboard

const EN_MONTH_NAMES = {
  '01': 'Jan',
  '02': 'Feb',
  '03': 'Mar',
  '04': 'Apr',
  '05': 'May',
  '06': 'Jun',
  '07': 'Jul',
  '08': 'Aug',
  '09': 'Sep',
  '10': 'Oct',
  '11': 'Nov',
  '12': 'Dec'
};

export function formatMonthLabel(m, lang = 'ar') {
  if (!m) return '';
  if (lang !== 'en') return m.label;
  const parts = String(m.ym || '').split('-');
  const eM = parts[1] || '';
  const endNum = parseInt(eM, 10) || eM;
  const sM = m.startDate ? m.startDate.slice(5, 7) : '';
  const mName = EN_MONTH_NAMES[eM] || eM;
  return `Month ${endNum} (${mName} • 21/${sM} → 20/${eM})`;
}

export function formatCycleLabel(c, lang = 'ar', isLatest = false) {
  if (!c) return '';
  if (lang !== 'en') return c.shortLabel || c.label;
  const eM = c.endDate ? c.endDate.slice(5, 7) : '';
  const sM = c.startDate ? c.startDate.slice(5, 7) : '';
  const endNum = parseInt(eM, 10) || eM;
  return `Month ${endNum}${isLatest ? ' (Current)' : ''} (21/${sM} - 20/${eM})`;
}

export function formatCurrency(val, lang = 'ar') {
  const num = Math.round(Number(val) || 0).toLocaleString();
  return lang === 'en' ? `${num} EGP` : `${num} ج`;
}

export function formatAgentProfile(agent, lang = 'ar') {
  if (!agent) return { badge: '', summary: '' };
  if (lang !== 'en') {
    return {
      badge: agent.profileBadge || '⚖️ متوازن',
      summary:
        agent.profileSummaryAr ||
        'عين الفحص (Magic Eye) — تحليل كامل لأسلوب شغل السيلز'
    };
  }
  const type = agent.profileType || 'balanced';
  if (type === 'none') {
    return {
      badge: '⏳ No Subscriptions',
      summary: 'No matched subscriptions recorded for this sales rep in the selected period.'
    };
  }
  if (type === 'new') {
    return {
      badge: '🟢 New Student Hunter',
      summary: `Primarily acquires first-time students (${agent.newPct || 0}% New • ${Math.round(agent.newRev || 0).toLocaleString()} EGP).`
    };
  }
  if (type === 'renewal') {
    return {
      badge: '🔵 Renewal Specialist',
      summary: `Primarily retains and renews existing students (${agent.renewalPct || 0}% Renewal • ${Math.round(agent.renewalRev || 0).toLocaleString()} EGP).`
    };
  }
  return {
    badge: '⚖️ Balanced (New + Renewal)',
    summary: `Balanced mix between New acquisitions (${agent.newPct || 0}%) and Renewals (${agent.renewalPct || 0}%).`
  };
}
