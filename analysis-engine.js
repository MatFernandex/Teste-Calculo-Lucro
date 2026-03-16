const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const DEFAULT_SOURCE_FILE = path.join(
  __dirname,
  'Relatorio_campanhas_2026-01-01_2026-01-31_diario.xlsx',
);
const SHEET_NAME = 'Relatório de campanha';

const MARGIN_PROFILES = {
  low: {
    key: 'low',
    label: 'Margem 10% a 15%',
    idealRoas: 34,
    lowRoasFloor: 20,
    investRangeLabel: '1% a 3%',
  },
  medium: {
    key: 'medium',
    label: 'Margem 15% a 20%',
    idealRoas: 20,
    lowRoasFloor: 15,
    investRangeLabel: '1% a 5%',
  },
  high: {
    key: 'high',
    label: 'Margem acima de 20%',
    idealRoas: 13,
    lowRoasFloor: 12,
    investRangeLabel: '1% a 8%',
  },
};

const DEFAULT_CONFIG = {
  marginProfile: 'high',
  highRoasThreshold: 50,
  maxAcos: 7,
  maxTacos: 7,
  lowImpressionsThreshold: 300,
  lowClicksThreshold: 5,
  budgetLossOpportunityThreshold: 20,
  rankingLossThreshold: 70,
  slightDeviationTolerancePct: 15,
  improvementThresholdPct: 20,
};

const COLUMN_MAP = {
  name: 'Nome',
  status: 'Status',
  budget: 'Orçamento',
  roasObjective: 'ROAS Objetivo',
  from: 'Desde',
  to: 'Até',
  impressions: 'Impressões',
  impressionShare: '% de impressões ganhas',
  budgetLoss: '% de impressões perdidas por orçamento',
  rankingLoss: '% de impressões perdidas por classificação',
  topSearchShare: '% de impressões ganhas nos primeiros resultados de busca',
  clicks: 'Cliques',
  cpc: 'CPC \n(Custo por clique)',
  ctr: 'CTR\n(Click through rate)',
  cvr: 'CVR\n(Conversion rate)',
  revenue: 'Receita\n(Moeda local)',
  investment: 'Investimento\n(Moeda local)',
  acos: 'ACOS\n(Investimento / Receitas)',
  tacos: 'TACOS\n(Investimento em Product Ads / Receitas totais)',
  roas: 'ROAS\n(Receitas / Investimento)',
  adSales: 'Vendas por publicidade\n(Diretas + Indiretas)',
  directSales: 'Vendas diretas',
  indirectSales: 'Vendas indiretas',
  directRevenue: 'Receita por ventas diretas\n(Moeda local)',
  indirectRevenue: 'Receita por vendas indiretas\n(Moeda local)',
  unitsSold: 'Unidades vendidas por publicidade',
};

function analyzeWorkbookFile(filePath = DEFAULT_SOURCE_FILE, options = {}) {
  const workbook = XLSX.readFile(filePath);
  return analyzeWorkbook(workbook, {
    ...options,
    fileName: path.basename(filePath),
  });
}

function analyzeWorkbookBuffer(buffer, options = {}) {
  const workbook = XLSX.read(buffer, { type: 'buffer' });
  return analyzeWorkbook(workbook, options);
}

function analyzeWorkbook(workbook, options = {}) {
  const config = normalizeConfig(options.config);
  const rows = readRows(workbook);
  const groupedCampaigns = groupRowsByCampaign(rows);
  const campaignAnalyses = [...groupedCampaigns.entries()]
    .map(([campaignName, campaignRows]) => analyzeCampaign(campaignName, campaignRows, config))
    .sort(sortCampaigns);

  const summary = buildSummary(campaignAnalyses);

  return {
    fileName: options.fileName || 'upload.xlsx',
    sourceSheet: SHEET_NAME,
    generatedAt: new Date().toISOString(),
    availableDateRange: getAvailableDateRange(rows),
    config,
    marginProfiles: Object.values(MARGIN_PROFILES),
    summary,
    campaigns: campaignAnalyses,
  };
}

function normalizeConfig(input = {}) {
  const marginProfile = MARGIN_PROFILES[input.marginProfile] ? input.marginProfile : DEFAULT_CONFIG.marginProfile;
  const profile = MARGIN_PROFILES[marginProfile];

  return {
    marginProfile,
    marginProfileLabel: profile.label,
    idealRoas: readNumber(input.idealRoas) ?? profile.idealRoas,
    lowRoasFloor: readNumber(input.lowRoasFloor) ?? profile.lowRoasFloor,
    highRoasThreshold: readNumber(input.highRoasThreshold) ?? DEFAULT_CONFIG.highRoasThreshold,
    maxAcos: readNumber(input.maxAcos) ?? DEFAULT_CONFIG.maxAcos,
    maxTacos: readNumber(input.maxTacos) ?? DEFAULT_CONFIG.maxTacos,
    lowImpressionsThreshold:
      readNumber(input.lowImpressionsThreshold) ?? DEFAULT_CONFIG.lowImpressionsThreshold,
    lowClicksThreshold: readNumber(input.lowClicksThreshold) ?? DEFAULT_CONFIG.lowClicksThreshold,
    budgetLossOpportunityThreshold:
      readNumber(input.budgetLossOpportunityThreshold) ?? DEFAULT_CONFIG.budgetLossOpportunityThreshold,
    rankingLossThreshold: readNumber(input.rankingLossThreshold) ?? DEFAULT_CONFIG.rankingLossThreshold,
    slightDeviationTolerancePct:
      readNumber(input.slightDeviationTolerancePct) ?? DEFAULT_CONFIG.slightDeviationTolerancePct,
    improvementThresholdPct:
      readNumber(input.improvementThresholdPct) ?? DEFAULT_CONFIG.improvementThresholdPct,
    investRangeLabel: profile.investRangeLabel,
  };
}

function readRows(workbook) {
  const worksheet = workbook.Sheets[SHEET_NAME];

  if (!worksheet) {
    throw new Error(`A aba ${SHEET_NAME} não foi encontrada na planilha.`);
  }

  const rawRows = XLSX.utils.sheet_to_json(worksheet, { defval: null, range: 1 });

  return rawRows
    .map((row) => normalizeRow(row))
    .filter((row) => row.name && row.fromDate);
}

function normalizeRow(row) {
  return {
    name: cleanText(row[COLUMN_MAP.name]),
    status: cleanText(row[COLUMN_MAP.status]) || 'Sem status',
    budget: readNumber(row[COLUMN_MAP.budget]),
    roasObjective: readNumber(row[COLUMN_MAP.roasObjective]),
    from: cleanText(row[COLUMN_MAP.from]),
    to: cleanText(row[COLUMN_MAP.to]),
    fromDate: parseDate(row[COLUMN_MAP.from]),
    toDate: parseDate(row[COLUMN_MAP.to]),
    impressions: readNumber(row[COLUMN_MAP.impressions]) ?? 0,
    impressionShare: readNumber(row[COLUMN_MAP.impressionShare]),
    budgetLoss: readNumber(row[COLUMN_MAP.budgetLoss]),
    rankingLoss: readNumber(row[COLUMN_MAP.rankingLoss]),
    topSearchShare: readNumber(row[COLUMN_MAP.topSearchShare]),
    clicks: readNumber(row[COLUMN_MAP.clicks]) ?? 0,
    cpc: readNumber(row[COLUMN_MAP.cpc]),
    ctr: readNumber(row[COLUMN_MAP.ctr]),
    cvr: readNumber(row[COLUMN_MAP.cvr]),
    revenue: readNumber(row[COLUMN_MAP.revenue]) ?? 0,
    investment: readNumber(row[COLUMN_MAP.investment]) ?? 0,
    acos: readNumber(row[COLUMN_MAP.acos]),
    tacos: readNumber(row[COLUMN_MAP.tacos]),
    roas: readNumber(row[COLUMN_MAP.roas]),
    adSales: readNumber(row[COLUMN_MAP.adSales]) ?? 0,
    directSales: readNumber(row[COLUMN_MAP.directSales]) ?? 0,
    indirectSales: readNumber(row[COLUMN_MAP.indirectSales]) ?? 0,
    directRevenue: readNumber(row[COLUMN_MAP.directRevenue]) ?? 0,
    indirectRevenue: readNumber(row[COLUMN_MAP.indirectRevenue]) ?? 0,
    unitsSold: readNumber(row[COLUMN_MAP.unitsSold]) ?? 0,
  };
}

function groupRowsByCampaign(rows) {
  const grouped = new Map();

  rows.forEach((row) => {
    if (!grouped.has(row.name)) {
      grouped.set(row.name, []);
    }

    grouped.get(row.name).push(row);
  });

  return grouped;
}

function analyzeCampaign(campaignName, rows, config) {
  const sortedRows = rows.slice().sort((a, b) => a.fromDate - b.fromDate);
  const lastDate = sortedRows[sortedRows.length - 1].toDate || sortedRows[sortedRows.length - 1].fromDate;
  const windows = {
    7: aggregateWindow(sortedRows, lastDate, 7),
    15: aggregateWindow(sortedRows, lastDate, 15),
    30: aggregateWindow(sortedRows, lastDate, 30),
    all: aggregateMetrics(sortedRows),
  };
  const trend = evaluateTrend(windows, config);
  const recommendations = buildRecommendations(sortedRows, windows, trend, config);
  const verdict = determineVerdict(recommendations, trend, windows, config);
  const latestRow = sortedRows[sortedRows.length - 1];

  return {
    campaignName,
    status: latestRow.status,
    latestDate: formatDate(lastDate),
    budget: latestRow.budget,
    currentRoasObjective: latestRow.roasObjective,
    windows,
    trend,
    verdict,
    recommendations,
    diagnostics: buildDiagnostics(windows, trend, config),
  };
}

function aggregateWindow(rows, lastDate, days) {
  const filteredRows = rows.filter((row) => {
    const currentDate = row.toDate || row.fromDate;
    return diffInDays(lastDate, currentDate) <= days - 1;
  });

  return aggregateMetrics(filteredRows, days);
}

function aggregateMetrics(rows, windowLabel = 'all') {
  const base = {
    windowLabel,
    rowCount: rows.length,
    impressions: 0,
    clicks: 0,
    revenue: 0,
    investment: 0,
    adSales: 0,
    directSales: 0,
    indirectSales: 0,
    directRevenue: 0,
    indirectRevenue: 0,
    unitsSold: 0,
    estimatedTotalRevenue: 0,
    cpc: null,
    ctr: null,
    cvr: null,
    acos: null,
    tacos: null,
    roas: null,
    avgTicket: null,
    impressionShare: null,
    budgetLoss: null,
    rankingLoss: null,
    topSearchShare: null,
  };

  if (!rows.length) {
    return base;
  }

  rows.forEach((row) => {
    base.impressions += row.impressions;
    base.clicks += row.clicks;
    base.revenue += row.revenue;
    base.investment += row.investment;
    base.adSales += row.adSales;
    base.directSales += row.directSales;
    base.indirectSales += row.indirectSales;
    base.directRevenue += row.directRevenue;
    base.indirectRevenue += row.indirectRevenue;
    base.unitsSold += row.unitsSold;

    if (row.tacos && row.investment > 0) {
      base.estimatedTotalRevenue += row.investment / (row.tacos / 100);
    }
  });

  base.cpc = safeDivide(base.investment, base.clicks);
  base.ctr = safePercentage(base.clicks, base.impressions);
  base.cvr = safePercentage(base.adSales, base.clicks);
  base.acos = safePercentage(base.investment, base.revenue);
  base.tacos = safePercentage(base.investment, base.estimatedTotalRevenue);
  base.roas = safeDivide(base.revenue, base.investment);
  base.avgTicket = safeDivide(base.revenue, base.adSales);
  base.impressionShare = weightedAverage(rows, 'impressionShare', 'impressions');
  base.budgetLoss = weightedAverage(rows, 'budgetLoss', 'impressions');
  base.rankingLoss = weightedAverage(rows, 'rankingLoss', 'impressions');
  base.topSearchShare = weightedAverage(rows, 'topSearchShare', 'impressions');

  return base;
}

function evaluateTrend(windows, config) {
  const shortWindow = windows[7];
  const midWindow = windows[15];
  const longWindow = windows[30];
  const toleranceMultiplier = 1 + config.slightDeviationTolerancePct / 100;
  const improvementMultiplier = 1 - config.improvementThresholdPct / 100;

  const acosImproving =
    isFiniteNumber(longWindow.acos) &&
    longWindow.acos > 0 &&
    isFiniteNumber(shortWindow.acos) &&
    shortWindow.acos <= longWindow.acos * improvementMultiplier;

  const roasImproving =
    isFiniteNumber(longWindow.roas) &&
    longWindow.roas > 0 &&
    isFiniteNumber(shortWindow.roas) &&
    shortWindow.roas >= longWindow.roas * (1 + config.improvementThresholdPct / 100);

  const slightRecentDeviation =
    isFiniteNumber(longWindow.acos) &&
    longWindow.acos <= config.maxAcos &&
    isFiniteNumber(shortWindow.acos) &&
    shortWindow.acos <= config.maxAcos * toleranceMultiplier;

  const shortWindowWeak =
    (isFiniteNumber(shortWindow.acos) && shortWindow.acos > config.maxAcos) ||
    (isFiniteNumber(shortWindow.roas) && shortWindow.roas < config.lowRoasFloor);

  const midWindowWeak =
    (isFiniteNumber(midWindow.acos) && midWindow.acos > config.maxAcos) ||
    (isFiniteNumber(midWindow.roas) && midWindow.roas < config.lowRoasFloor);

  const longWindowHealthy =
    (isFiniteNumber(longWindow.acos) && longWindow.acos <= config.maxAcos) ||
    (isFiniteNumber(longWindow.roas) && longWindow.roas > 0 && longWindow.roas >= config.idealRoas);

  const persistentDecline = longWindowHealthy && midWindowWeak && shortWindowWeak;
  const holdByTrend = acosImproving || roasImproving || (longWindowHealthy && slightRecentDeviation);

  let summary = 'Sem sinais fortes de tendência.';

  if (holdByTrend && !persistentDecline) {
    summary = 'A campanha ainda mostra melhora ou uma oscilação recente tolerável. O ideal é monitorar antes de mexer.';
  } else if (persistentDecline) {
    summary = 'A campanha piorou em sequência nas janelas recentes e precisa de ajuste.';
  } else if (shortWindowWeak) {
    summary = 'A janela mais recente ficou abaixo do ideal e pede atenção.';
  }

  return {
    holdByTrend,
    persistentDecline,
    acosImproving,
    roasImproving,
    slightRecentDeviation,
    summary,
  };
}

function buildRecommendations(rows, windows, trend, config) {
  const shortWindow = windows[7];
  const longWindow = windows[30];
  const fullWindow = windows.all;
  const latestObjective = rows[rows.length - 1].roasObjective;
  const avgTicket = shortWindow.avgTicket || longWindow.avgTicket || fullWindow.avgTicket;
  const hasLowVolumeSignal =
    shortWindow.impressions < config.lowImpressionsThreshold || shortWindow.clicks < config.lowClicksThreshold;
  const hasZeroSalesWithSpend = shortWindow.adSales === 0 && shortWindow.investment > 0;
  const recommendations = [];

  if (trend.holdByTrend && !trend.persistentDecline) {
    recommendations.push({
      severity: 'positive',
      action: 'Manter a campanha e acompanhar a próxima janela.',
      reason:
        'O documento orienta a não alterar campanhas que ainda estão melhorando ou tiveram apenas uma oscilação pequena nos últimos dias.',
    });
  }

  if (
    !trend.holdByTrend &&
    (hasLowVolumeSignal || hasZeroSalesWithSpend)
  ) {
    recommendations.push({
      severity: hasZeroSalesWithSpend ? 'high' : 'medium',
      action: buildRoasAction(latestObjective, -10),
      reason:
        'Pouca impressão, poucos cliques ou ausência de vendas indicam necessidade de testar mais alcance, reduzindo o ROAS objetivo em 10%.',
    });
  }

  if (isFiniteNumber(shortWindow.roas) && shortWindow.roas > config.highRoasThreshold) {
    recommendations.push({
      severity: 'medium',
      action: buildRoasAction(latestObjective, -10),
      reason:
        'ROAS muito acima da média pode estar sacrificando volume. O documento sugere baixar 10% para buscar um cenário mais escalável.',
    });
  }

  if (
    !trend.holdByTrend &&
    shortWindow.adSales > 0 &&
    shortWindow.revenue > 0 &&
    isFiniteNumber(shortWindow.roas) &&
    shortWindow.roas < config.lowRoasFloor
  ) {
    recommendations.push({
      severity: 'high',
      action: buildRoasAction(latestObjective, 20),
      reason:
        `ROAS abaixo do piso ideal de ${formatNumber(config.lowRoasFloor)} indica baixa eficiência e pede aumento de 20% no ROAS objetivo.`,
    });
  }

  if (avgTicket && isFiniteNumber(shortWindow.cpc) && shortWindow.cpc >= avgTicket / 20) {
    recommendations.push({
      severity: 'high',
      action: buildRoasAction(latestObjective, 20),
      reason:
        'O custo por clique está caro em relação ao ticket médio da campanha. O documento trata esse cenário como ajuste para cima do ROAS.',
    });
  }

  if (avgTicket && shortWindow.investment >= avgTicket * 0.5 && shortWindow.adSales === 0) {
    recommendations.push({
      severity: 'critical',
      action: 'Pausar a campanha e revisar anúncio, preço, copy, imagens e vídeos.',
      reason:
        'A campanha consumiu pelo menos metade de um ticket médio sem vender no período recente, o que entra no critério de pausa descrito no documento.',
    });
  }

  if (!trend.holdByTrend && isFiniteNumber(shortWindow.acos) && shortWindow.acos > config.maxAcos) {
    recommendations.push({
      severity: shortWindow.acos > config.maxAcos * 1.5 ? 'critical' : 'high',
      action: buildRoasAction(latestObjective, 20),
      reason: `ACOS acima de ${formatPercent(config.maxAcos)} pede aumento de 20% no ROAS objetivo para proteger a margem.`,
    });
  }

  if (isFiniteNumber(shortWindow.acos) && shortWindow.acos < config.maxAcos * 0.6 && shortWindow.adSales > 0) {
    recommendations.push({
      severity: 'positive',
      action: buildRoasAction(latestObjective, -10),
      reason:
        'ACOS muito abaixo do limite aceitável abre espaço para reduzir o ROAS objetivo e buscar mais volume sem comprometer tanto a margem.',
    });
  }

  if (isFiniteNumber(shortWindow.tacos) && shortWindow.tacos > config.maxTacos) {
    recommendations.push({
      severity: 'medium',
      action: 'Revisar a proporção de vendas via ads e conferir se a receita total está sustentando o investimento.',
      reason: `TACOS acima de ${formatPercent(config.maxTacos)} exige atenção à dependência da venda patrocinada.`,
    });
  }

  if (
    isFiniteNumber(shortWindow.budgetLoss) &&
    shortWindow.budgetLoss > config.budgetLossOpportunityThreshold &&
    isFiniteNumber(shortWindow.acos) &&
    shortWindow.acos <= config.maxAcos
  ) {
    recommendations.push({
      severity: 'medium',
      action: 'Aumentar o orçamento da campanha de forma controlada.',
      reason:
        'Há perda relevante por orçamento mesmo com ACOS aceitável, o que sinaliza oportunidade de escala conforme a orientação da planilha.',
    });
  }

  if (
    isFiniteNumber(shortWindow.rankingLoss) &&
    shortWindow.rankingLoss > config.rankingLossThreshold &&
    !trend.holdByTrend
  ) {
    recommendations.push({
      severity: 'medium',
      action: 'Revisar relevância do anúncio, preço e qualidade criativa antes de insistir em escala.',
      reason:
        'A campanha perde muita impressão por classificação, o que costuma apontar limitação de relevância ou competitividade.',
    });
  }

  if (!recommendations.length) {
    recommendations.push({
      severity: 'positive',
      action: 'Campanha está dentro dos critérios atuais. Continuar monitorando.',
      reason: 'Nenhum gatilho crítico do documento foi ativado com os dados disponíveis.',
    });
  }

  return dedupeRecommendations(recommendations);
}

function determineVerdict(recommendations, trend, windows, config) {
  const score = recommendations.reduce((total, recommendation) => total + severityScore(recommendation.severity), 0);
  const shortWindow = windows[7];
  const hasCritical = recommendations.some((recommendation) => recommendation.severity === 'critical');
  const hasHigh = recommendations.some((recommendation) => recommendation.severity === 'high');
  const healthyShortWindow =
    (isFiniteNumber(shortWindow.acos) && shortWindow.acos <= config.maxAcos) ||
    (isFiniteNumber(shortWindow.roas) && shortWindow.roas >= config.idealRoas);

  if (hasCritical || score >= 5 || (trend.persistentDecline && hasHigh)) {
    return {
      label: 'Ruim',
      tone: 'bad',
      reason: 'Há sinais de ineficiência persistente ou necessidade clara de intervenção.',
    };
  }

  if (score >= 2 || !healthyShortWindow || shortWindow.adSales === 0) {
    return {
      label: 'Atenção',
      tone: 'warning',
      reason: 'A campanha precisa de monitoramento próximo ou algum ajuste pontual.',
    };
  }

  return {
    label: 'Bom',
    tone: 'good',
    reason: 'Os indicadores recentes estão saudáveis para a régua configurada.',
  };
}

function buildDiagnostics(windows, trend, config) {
  return [
    diagnosticItem('ROAS ideal', formatNumber(config.idealRoas), 'target'),
    diagnosticItem('ACOS limite', formatPercent(config.maxAcos), 'target'),
    diagnosticItem('TACOS limite', formatPercent(config.maxTacos), 'target'),
    diagnosticItem('7 dias ROAS', formatNumber(windows[7].roas), scoreMetric(windows[7].roas, config.idealRoas, 'higher')),
    diagnosticItem('7 dias ACOS', formatPercent(windows[7].acos), scoreMetric(windows[7].acos, config.maxAcos, 'lower')),
    diagnosticItem('7 dias TACOS', formatPercent(windows[7].tacos), scoreMetric(windows[7].tacos, config.maxTacos, 'lower')),
    diagnosticItem('Tendência', trend.summary, trend.persistentDecline ? 'bad' : trend.holdByTrend ? 'good' : 'warning'),
  ];
}

function buildSummary(campaigns) {
  const summary = {
    totalCampaigns: campaigns.length,
    good: 0,
    warning: 0,
    bad: 0,
    avgRoas7d: 0,
    avgAcos7d: 0,
    withSales7d: 0,
    topPriorities: [],
  };

  campaigns.forEach((campaign) => {
    if (campaign.verdict.tone === 'good') {
      summary.good += 1;
    } else if (campaign.verdict.tone === 'warning') {
      summary.warning += 1;
    } else {
      summary.bad += 1;
    }

    if (isFiniteNumber(campaign.windows[7].roas)) {
      summary.avgRoas7d += campaign.windows[7].roas;
    }

    if (isFiniteNumber(campaign.windows[7].acos)) {
      summary.avgAcos7d += campaign.windows[7].acos;
    }

    if (campaign.windows[7].adSales > 0) {
      summary.withSales7d += 1;
    }
  });

  summary.avgRoas7d = campaigns.length ? summary.avgRoas7d / campaigns.length : 0;
  summary.avgAcos7d = campaigns.length ? summary.avgAcos7d / campaigns.length : 0;
  summary.topPriorities = campaigns.slice(0, 5).map((campaign) => ({
    campaignName: campaign.campaignName,
    verdict: campaign.verdict.label,
    mainAction: campaign.recommendations[0]?.action || 'Monitorar',
  }));

  return summary;
}

function getAvailableDateRange(rows) {
  if (!rows.length) {
    return null;
  }

  const sortedDates = rows
    .map((row) => row.toDate || row.fromDate)
    .filter(Boolean)
    .sort((a, b) => a - b);

  return {
    from: formatDate(sortedDates[0]),
    to: formatDate(sortedDates[sortedDates.length - 1]),
    totalDays: diffInDays(sortedDates[sortedDates.length - 1], sortedDates[0]) + 1,
  };
}

function dedupeRecommendations(recommendations) {
  const seen = new Set();

  return recommendations.filter((recommendation) => {
    const key = `${recommendation.action}-${recommendation.reason}`;

    if (seen.has(key)) {
      return false;
    }

    seen.add(key);
    return true;
  });
}

function buildRoasAction(currentRoasObjective, deltaPct) {
  if (!isFiniteNumber(currentRoasObjective)) {
    return `${deltaPct > 0 ? 'Aumentar' : 'Reduzir'} o ROAS objetivo em ${Math.abs(deltaPct)}%.`;
  }

  const nextValue = currentRoasObjective * (1 + deltaPct / 100);
  return `${deltaPct > 0 ? 'Aumentar' : 'Reduzir'} o ROAS objetivo em ${Math.abs(deltaPct)}% (${formatNumber(currentRoasObjective)} -> ${formatNumber(nextValue)}).`;
}

function severityScore(severity) {
  if (severity === 'critical') {
    return 4;
  }

  if (severity === 'high') {
    return 2;
  }

  if (severity === 'medium') {
    return 1;
  }

  return 0;
}

function sortCampaigns(a, b) {
  return severityWeight(b) - severityWeight(a) || b.windows[7].investment - a.windows[7].investment;
}

function severityWeight(campaign) {
  return campaign.recommendations.reduce((total, recommendation) => total + severityScore(recommendation.severity), 0);
}

function scoreMetric(value, target, direction) {
  if (!isFiniteNumber(value)) {
    return 'warning';
  }

  if (direction === 'higher') {
    return value >= target ? 'good' : 'bad';
  }

  return value <= target ? 'good' : 'bad';
}

function diagnosticItem(label, value, tone) {
  return { label, value, tone };
}

function weightedAverage(rows, valueKey, weightKey) {
  let weightedTotal = 0;
  let totalWeight = 0;

  rows.forEach((row) => {
    const value = row[valueKey];
    const weight = row[weightKey] || 0;

    if (isFiniteNumber(value) && weight > 0) {
      weightedTotal += value * weight;
      totalWeight += weight;
    }
  });

  return totalWeight > 0 ? weightedTotal / totalWeight : null;
}

function safeDivide(value, base) {
  return base > 0 ? value / base : null;
}

function safePercentage(value, base) {
  return base > 0 ? (value / base) * 100 : null;
}

function readNumber(value) {
  if (value === null || value === undefined || value === '' || value === '-') {
    return null;
  }

  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : null;
  }

  const normalized = String(value)
    .replace(/R\$/g, '')
    .replace(/%/g, '')
    .replace(/\./g, '')
    .replace(/,/g, '.')
    .trim();

  if (!normalized) {
    return null;
  }

  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : null;
}

function cleanText(value) {
  if (value === null || value === undefined) {
    return null;
  }

  const normalized = String(value).replace(/\s+/g, ' ').trim();
  return normalized || null;
}

function parseDate(value) {
  if (!value) {
    return null;
  }

  const parsed = new Date(`${value}T00:00:00`);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

function diffInDays(later, earlier) {
  const millisecondsPerDay = 1000 * 60 * 60 * 24;
  return Math.floor((later - earlier) / millisecondsPerDay);
}

function formatDate(date) {
  return date instanceof Date && !Number.isNaN(date.getTime()) ? date.toISOString().slice(0, 10) : null;
}

function formatNumber(value) {
  return isFiniteNumber(value) ? value.toFixed(value >= 10 ? 1 : 2) : 'n/d';
}

function formatPercent(value) {
  return isFiniteNumber(value) ? `${value.toFixed(2)}%` : 'n/d';
}

function isFiniteNumber(value) {
  return typeof value === 'number' && Number.isFinite(value);
}

module.exports = {
  analyzeWorkbookBuffer,
  analyzeWorkbookFile,
  DEFAULT_CONFIG,
  DEFAULT_SOURCE_FILE,
  MARGIN_PROFILES,
};