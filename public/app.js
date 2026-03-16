const state = {
  result: null,
  activeFilter: 'all',
  search: '',
  marginProfiles: [],
};

const elements = {
  form: document.querySelector('#analysis-form'),
  fileInput: document.querySelector('#spreadsheet-input'),
  marginProfile: document.querySelector('#margin-profile'),
  idealRoas: document.querySelector('#ideal-roas'),
  lowRoasFloor: document.querySelector('#low-roas-floor'),
  highRoasThreshold: document.querySelector('#high-roas-threshold'),
  maxAcos: document.querySelector('#max-acos'),
  maxTacos: document.querySelector('#max-tacos'),
  lowImpressionsThreshold: document.querySelector('#low-impressions-threshold'),
  lowClicksThreshold: document.querySelector('#low-clicks-threshold'),
  budgetLossThreshold: document.querySelector('#budget-loss-threshold'),
  rankingLossThreshold: document.querySelector('#ranking-loss-threshold'),
  slightDeviationTolerance: document.querySelector('#slight-deviation-tolerance'),
  improvementThreshold: document.querySelector('#improvement-threshold'),
  resetButton: document.querySelector('#reset-button'),
  summaryCards: document.querySelector('#summary-cards'),
  summaryText: document.querySelector('#summary-text'),
  sourceFile: document.querySelector('#source-file'),
  dateRange: document.querySelector('#date-range'),
  priorityList: document.querySelector('#priority-list'),
  campaignList: document.querySelector('#campaign-list'),
  searchInput: document.querySelector('#search-input'),
  filterChips: [...document.querySelectorAll('.filter-chip')],
  template: document.querySelector('#campaign-card-template'),
};

boot();

async function boot() {
  bindEvents();
  await requestAnalysis();
}

function bindEvents() {
  elements.form.addEventListener('submit', async (event) => {
    event.preventDefault();
    await requestAnalysis();
  });

  elements.resetButton.addEventListener('click', async () => {
    elements.fileInput.value = '';
    await requestAnalysis();
  });

  elements.marginProfile.addEventListener('change', () => {
    const profile = state.marginProfiles.find((item) => item.key === elements.marginProfile.value);

    if (!profile) {
      return;
    }

    elements.idealRoas.value = profile.idealRoas;
    elements.lowRoasFloor.value = profile.lowRoasFloor;
  });

  elements.searchInput.addEventListener('input', () => {
    state.search = elements.searchInput.value.trim().toLowerCase();
    renderCampaigns();
  });

  elements.filterChips.forEach((chip) => {
    chip.addEventListener('click', () => {
      state.activeFilter = chip.dataset.filter;
      elements.filterChips.forEach((item) => item.classList.toggle('active', item === chip));
      renderCampaigns();
    });
  });
}

async function requestAnalysis() {
  setLoadingState(true);

  try {
    const file = elements.fileInput.files[0];
    const payload = {
      config: collectConfig(),
    };

    if (file) {
      payload.fileName = file.name;
      payload.workbookBase64 = await fileToBase64(file);
    }

    const response = await fetch('/api/analyze', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify(payload),
    });

    if (!response.ok) {
      throw new Error('Não foi possível analisar a planilha.');
    }

    const result = await response.json();
    state.result = result;
    state.marginProfiles = result.marginProfiles || [];
    fillConfigForm(result.config, state.marginProfiles);
    renderAll();
  } catch (error) {
    elements.summaryText.textContent = error.message;
    elements.campaignList.innerHTML = `<div class="empty-state">${error.message}</div>`;
  } finally {
    setLoadingState(false);
  }
}

function collectConfig() {
  return {
    marginProfile: elements.marginProfile.value || undefined,
    idealRoas: toNullableNumber(elements.idealRoas.value),
    lowRoasFloor: toNullableNumber(elements.lowRoasFloor.value),
    highRoasThreshold: toNullableNumber(elements.highRoasThreshold.value),
    maxAcos: toNullableNumber(elements.maxAcos.value),
    maxTacos: toNullableNumber(elements.maxTacos.value),
    lowImpressionsThreshold: toNullableNumber(elements.lowImpressionsThreshold.value),
    lowClicksThreshold: toNullableNumber(elements.lowClicksThreshold.value),
    budgetLossOpportunityThreshold: toNullableNumber(elements.budgetLossThreshold.value),
    rankingLossThreshold: toNullableNumber(elements.rankingLossThreshold.value),
    slightDeviationTolerancePct: toNullableNumber(elements.slightDeviationTolerance.value),
    improvementThresholdPct: toNullableNumber(elements.improvementThreshold.value),
  };
}

function fillConfigForm(config, profiles) {
  const hasOptions = elements.marginProfile.options.length > 0;

  if (!hasOptions) {
    elements.marginProfile.innerHTML = profiles
      .map((profile) => `<option value="${profile.key}">${profile.label}</option>`)
      .join('');
  }

  elements.marginProfile.value = config.marginProfile;
  elements.idealRoas.value = config.idealRoas;
  elements.lowRoasFloor.value = config.lowRoasFloor;
  elements.highRoasThreshold.value = config.highRoasThreshold;
  elements.maxAcos.value = config.maxAcos;
  elements.maxTacos.value = config.maxTacos;
  elements.lowImpressionsThreshold.value = config.lowImpressionsThreshold;
  elements.lowClicksThreshold.value = config.lowClicksThreshold;
  elements.budgetLossThreshold.value = config.budgetLossOpportunityThreshold;
  elements.rankingLossThreshold.value = config.rankingLossThreshold;
  elements.slightDeviationTolerance.value = config.slightDeviationTolerancePct;
  elements.improvementThreshold.value = config.improvementThresholdPct;
}

function renderAll() {
  renderSummary();
  renderPriorities();
  renderCampaigns();
}

function renderSummary() {
  const { summary, availableDateRange, fileName, campaigns } = state.result;

  elements.sourceFile.textContent = fileName;
  elements.dateRange.textContent = `${availableDateRange.from} a ${availableDateRange.to}`;
  elements.summaryText.textContent = `${summary.totalCampaigns} campanhas analisadas. ${summary.withSales7d} tiveram vendas nos últimos 7 dias.`;

  const cards = [
    { label: 'Campanhas', value: summary.totalCampaigns },
    { label: 'Bom', value: summary.good },
    { label: 'Atenção', value: summary.warning },
    { label: 'Ruim', value: summary.bad },
    { label: 'ROAS médio 7d', value: formatNumber(summary.avgRoas7d) },
    { label: 'ACOS médio 7d', value: formatPercent(summary.avgAcos7d) },
  ];

  elements.summaryCards.innerHTML = cards
    .map(
      (card) => `
        <article class="summary-card">
          <span>${card.label}</span>
          <strong>${card.value}</strong>
        </article>
      `,
    )
    .join('');

  if (!campaigns.length) {
    elements.summaryText.textContent = 'Nenhuma campanha encontrada na planilha.';
  }
}

function renderPriorities() {
  const priorities = state.result.summary.topPriorities || [];

  elements.priorityList.innerHTML = priorities
    .map(
      (item) => `
        <div class="priority-item">
          <div>
            <strong>${escapeHtml(item.campaignName)}</strong>
            <p>${escapeHtml(item.mainAction)}</p>
          </div>
          <span class="verdict-badge ${toneClass(item.verdict)}">${item.verdict}</span>
        </div>
      `,
    )
    .join('');
}

function renderCampaigns() {
  const campaigns = getFilteredCampaigns();

  if (!campaigns.length) {
    elements.campaignList.innerHTML = '<div class="empty-state">Nenhuma campanha corresponde ao filtro atual.</div>';
    return;
  }

  const fragment = document.createDocumentFragment();

  campaigns.forEach((campaign) => {
    const card = elements.template.content.firstElementChild.cloneNode(true);
    const verdictBadge = card.querySelector('.verdict-badge');

    card.querySelector('.campaign-name').textContent = campaign.campaignName;
    card.querySelector('.campaign-meta').textContent = `${campaign.status} • última data ${campaign.latestDate} • ROAS objetivo ${formatNumber(campaign.currentRoasObjective)}`;
    verdictBadge.textContent = campaign.verdict.label;
    verdictBadge.classList.add(toneClass(campaign.verdict.tone));

    card.querySelector('.metrics-grid').innerHTML = [
      metricBox('7d ROAS', formatNumber(campaign.windows[7].roas)),
      metricBox('7d ACOS', formatPercent(campaign.windows[7].acos)),
      metricBox('7d TACOS', formatPercent(campaign.windows[7].tacos)),
      metricBox('15d ROAS', formatNumber(campaign.windows[15].roas)),
      metricBox('15d ACOS', formatPercent(campaign.windows[15].acos)),
      metricBox('30d ROAS', formatNumber(campaign.windows[30].roas)),
    ].join('');

    card.querySelector('.diagnostics-list').innerHTML = campaign.diagnostics
      .map(
        (item) => `
          <div class="diagnostic-chip ${toneClass(item.tone)}">
            <small>${item.label}</small>
            <strong>${item.value}</strong>
          </div>
        `,
      )
      .join('');

    card.querySelector('.recommendation-list').innerHTML = campaign.recommendations
      .map(
        (recommendation) => `
          <div class="recommendation-item ${recommendation.severity}">
            <strong>${escapeHtml(recommendation.action)}</strong>
            <p>${escapeHtml(recommendation.reason)}</p>
          </div>
        `,
      )
      .join('');

    fragment.appendChild(card);
  });

  elements.campaignList.innerHTML = '';
  elements.campaignList.appendChild(fragment);
}

function getFilteredCampaigns() {
  return state.result.campaigns.filter((campaign) => {
    const matchesFilter =
      state.activeFilter === 'all' || campaign.verdict.label.toLowerCase() === state.activeFilter.toLowerCase();
    const matchesSearch = campaign.campaignName.toLowerCase().includes(state.search);
    return matchesFilter && matchesSearch;
  });
}

function metricBox(label, value) {
  return `
    <div class="metric-box">
      <span>${label}</span>
      <strong>${value}</strong>
    </div>
  `;
}

function setLoadingState(isLoading) {
  elements.summaryText.textContent = isLoading ? 'Processando planilha e regras...' : elements.summaryText.textContent;
}

function toneClass(value) {
  if (value === 'good' || value === 'Bom') {
    return 'tone-good';
  }

  if (value === 'warning' || value === 'Atenção') {
    return 'tone-warning';
  }

  return 'tone-bad';
}

function formatNumber(value) {
  if (!Number.isFinite(value)) {
    return 'n/d';
  }

  return new Intl.NumberFormat('pt-BR', {
    minimumFractionDigits: value >= 10 ? 1 : 2,
    maximumFractionDigits: value >= 10 ? 1 : 2,
  }).format(value);
}

function formatPercent(value) {
  if (!Number.isFinite(value)) {
    return 'n/d';
  }

  return `${new Intl.NumberFormat('pt-BR', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(value)}%`;
}

function toNullableNumber(value) {
  if (value === '' || value === null || value === undefined) {
    return undefined;
  }

  const number = Number(value);
  return Number.isFinite(number) ? number : undefined;
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();

    reader.onload = () => {
      const result = String(reader.result || '');
      const [, base64] = result.split(',');
      resolve(base64);
    };

    reader.onerror = () => reject(new Error('Falha ao ler o arquivo enviado.'));
    reader.readAsDataURL(file);
  });
}

function escapeHtml(value) {
  return String(value)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#39;');
}