(() => {
  'use strict';

  const REQUIRED_HEADERS = [
    'StaffName',
    'RegistrationId',
    'Shift',
    'Category',
    'AircraftGroup',
    'AircraftType',
    'AuthorisationNo',
    'AuthorisationGroup',
    'AdditionalInfo',
    'AuthorisationType',
    'Rating',
    'DIVISION_DESCRIPTION',
    'DEPARTMENT_DESCRIPTION'
  ];

  const state = {
    headers: [],
    rows: [],
    col: {},
    people: [],
    filtered: [],
    sourceFile: '',
    page: 1,
    pageSize: 24,
    filters: {
      query: '',
      shift: '',
      category: '',
      authGroup: '',
      authType: '',
      aircraft: '',
      division: '',
      department: ''
    },
    sort: 'nameAsc'
  };

  const el = {
    statusBar: document.getElementById('statusBar'),
    statusText: document.getElementById('statusText'),
    kpiPeople: document.getElementById('kpiPeople'),
    kpiRows: document.getElementById('kpiRows'),
    kpiVisible: document.getElementById('kpiVisible'),
    kpiSource: document.getElementById('kpiSource'),
    searchInput: document.getElementById('searchInput'),
    shiftFilter: document.getElementById('shiftFilter'),
    categoryFilter: document.getElementById('categoryFilter'),
    authGroupFilter: document.getElementById('authGroupFilter'),
    authTypeFilter: document.getElementById('authTypeFilter'),
    aircraftFilter: document.getElementById('aircraftFilter'),
    divisionFilter: document.getElementById('divisionFilter'),
    departmentFilter: document.getElementById('departmentFilter'),
    aircraftList: document.getElementById('aircraftList'),
    divisionList: document.getElementById('divisionList'),
    departmentList: document.getElementById('departmentList'),
    sortSelect: document.getElementById('sortSelect'),
    pageSizeSelect: document.getElementById('pageSizeSelect'),
    clearFiltersBtn: document.getElementById('clearFiltersBtn'),
    resetDataBtn: document.getElementById('resetDataBtn'),
    excelInput: document.getElementById('excelInput'),
    resultInfo: document.getElementById('resultInfo'),
    cardsContainer: document.getElementById('cardsContainer'),
    pagination: document.getElementById('pagination'),
    topPagination: document.getElementById('topPagination'),
    emptyTemplate: document.getElementById('emptyTemplate')
  };

  const numberFormat = new Intl.NumberFormat('tr-TR');

  function normalize(value) {
    return String(value ?? '')
      .toLocaleLowerCase('tr-TR')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .trim();
  }

  function canonicalHeader(value) {
    return normalize(value).replace(/[^a-z0-9_]/g, '');
  }

  function escapeHtml(value) {
    return String(value ?? '')
      .replaceAll('&', '&amp;')
      .replaceAll('<', '&lt;')
      .replaceAll('>', '&gt;')
      .replaceAll('"', '&quot;')
      .replaceAll("'", '&#039;');
  }

  function formatCount(value) {
    return numberFormat.format(value || 0);
  }

  function cleanCell(value) {
    if (value === null || value === undefined) return '';
    return typeof value === 'string' ? value.trim() : value;
  }

  function valueOf(row, key) {
    const index = state.col[key];
    if (index === undefined) return '';
    return cleanCell(row[index]);
  }

  function uniqueSorted(values) {
    return [...new Set(values.filter(Boolean).map(value => String(value).trim()).filter(Boolean))]
      .sort((a, b) => a.localeCompare(b, 'tr'));
  }

  function topCounts(values, limit = 4) {
    const map = new Map();
    values.filter(Boolean).forEach(item => {
      const key = String(item).trim();
      if (!key) return;
      map.set(key, (map.get(key) || 0) + 1);
    });

    return [...map.entries()]
      .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'tr'))
      .slice(0, limit);
  }

  function setStatus(message, type = 'ok') {
    el.statusText.textContent = message;
    el.statusBar.classList.remove('ok', 'error');
    el.statusBar.classList.add(type);
  }

  function setData(payload) {
    const headers = payload.headers.map(header => String(header || '').trim());
    const col = Object.fromEntries(headers.map((header, index) => [header, index]));
    const missing = REQUIRED_HEADERS.filter(header => col[header] === undefined);

    if (missing.length) {
      throw new Error(`Excel formatı uyumsuz. Eksik kolonlar: ${missing.join(', ')}`);
    }

    state.headers = headers;
    state.col = col;
    state.rows = payload.rows
      .filter(row => Array.isArray(row))
      .map(row => REQUIRED_HEADERS.map(header => cleanCell(row[col[header]])));
    state.col = Object.fromEntries(REQUIRED_HEADERS.map((header, index) => [header, index]));
    state.sourceFile = payload.sourceFile || 'Yüklenen veri';
    state.page = 1;

    buildPeople();
    buildFilterOptions();
    applyFilters();
    setStatus(`${formatCount(state.rows.length)} satır başarıyla yüklendi. Personel kartları oluşturuldu.`, 'ok');
  }

  function buildPeople() {
    const peopleMap = new Map();

    state.rows.forEach((row, rowIndex) => {
      const staffName = String(valueOf(row, 'StaffName') || 'İsimsiz Personel');
      const registrationId = String(valueOf(row, 'RegistrationId') || 'Sicil Yok');
      const key = `${registrationId}::${staffName}`;

      if (!peopleMap.has(key)) {
        peopleMap.set(key, {
          key,
          staffName,
          registrationId,
          shifts: new Set(),
          categories: new Set(),
          aircraftGroups: new Set(),
          aircraftTypes: new Set(),
          authGroups: new Set(),
          authTypes: new Set(),
          ratings: new Set(),
          divisions: new Set(),
          departments: new Set(),
          authorisations: [],
          searchBlob: ''
        });
      }

      const person = peopleMap.get(key);
      const record = {
        rowIndex,
        shift: String(valueOf(row, 'Shift') || ''),
        category: String(valueOf(row, 'Category') || ''),
        aircraftGroup: String(valueOf(row, 'AircraftGroup') || ''),
        aircraftType: String(valueOf(row, 'AircraftType') || ''),
        authorisationNo: String(valueOf(row, 'AuthorisationNo') || ''),
        authorisationGroup: String(valueOf(row, 'AuthorisationGroup') || ''),
        additionalInfo: String(valueOf(row, 'AdditionalInfo') || ''),
        authorisationType: String(valueOf(row, 'AuthorisationType') || ''),
        rating: String(valueOf(row, 'Rating') || ''),
        division: String(valueOf(row, 'DIVISION_DESCRIPTION') || ''),
        department: String(valueOf(row, 'DEPARTMENT_DESCRIPTION') || '')
      };

      person.authorisations.push(record);
      addToSet(person.shifts, record.shift);
      addToSet(person.categories, record.category);
      addToSet(person.aircraftGroups, record.aircraftGroup);
      addToSet(person.aircraftTypes, record.aircraftType);
      addToSet(person.authGroups, record.authorisationGroup);
      addToSet(person.authTypes, record.authorisationType);
      addToSet(person.ratings, record.rating);
      addToSet(person.divisions, record.division);
      addToSet(person.departments, record.department);
    });

    state.people = [...peopleMap.values()].map(person => {
      const searchableParts = [
        person.staffName,
        person.registrationId,
        ...person.shifts,
        ...person.categories,
        ...person.aircraftGroups,
        ...person.aircraftTypes,
        ...person.authGroups,
        ...person.authTypes,
        ...person.ratings,
        ...person.divisions,
        ...person.departments,
        ...person.authorisations.flatMap(item => [item.authorisationNo, item.additionalInfo])
      ];

      return {
        ...person,
        shiftsArray: uniqueSorted([...person.shifts]),
        categoriesArray: uniqueSorted([...person.categories]),
        aircraftGroupsArray: uniqueSorted([...person.aircraftGroups]),
        aircraftTypesArray: uniqueSorted([...person.aircraftTypes]),
        authGroupsArray: uniqueSorted([...person.authGroups]),
        authTypesArray: uniqueSorted([...person.authTypes]),
        ratingsArray: uniqueSorted([...person.ratings]),
        divisionsArray: uniqueSorted([...person.divisions]),
        departmentsArray: uniqueSorted([...person.departments]),
        topAircraftGroups: topCounts(person.authorisations.map(item => item.aircraftGroup), 4),
        topAuthTypes: topCounts(person.authorisations.map(item => item.authorisationType), 4),
        searchBlob: normalize(searchableParts.join(' | '))
      };
    });
  }

  function addToSet(set, value) {
    const text = String(value || '').trim();
    if (text) set.add(text);
  }

  function buildFilterOptions() {
    populateSelect(el.shiftFilter, 'Tüm Shiftler', uniqueSorted(state.rows.map(row => valueOf(row, 'Shift'))));
    populateSelect(el.categoryFilter, 'Tüm Kategoriler', uniqueSorted(state.rows.map(row => valueOf(row, 'Category'))));
    populateSelect(el.authGroupFilter, 'Tüm Yetki Grupları', uniqueSorted(state.rows.map(row => valueOf(row, 'AuthorisationGroup'))));
    populateSelect(el.authTypeFilter, 'Tüm Yetki Tipleri', uniqueSorted(state.rows.map(row => valueOf(row, 'AuthorisationType'))));

    populateDatalist(el.aircraftList, uniqueSorted([
      ...state.rows.map(row => valueOf(row, 'AircraftGroup')),
      ...state.rows.map(row => valueOf(row, 'AircraftType'))
    ]));
    populateDatalist(el.divisionList, uniqueSorted(state.rows.map(row => valueOf(row, 'DIVISION_DESCRIPTION'))));
    populateDatalist(el.departmentList, uniqueSorted(state.rows.map(row => valueOf(row, 'DEPARTMENT_DESCRIPTION'))));
  }

  function populateSelect(select, label, options) {
    const previous = select.value;
    select.innerHTML = `<option value="">${escapeHtml(label)}</option>` +
      options.map(option => `<option value="${escapeHtml(option)}">${escapeHtml(option)}</option>`).join('');
    select.value = options.includes(previous) ? previous : '';
  }

  function populateDatalist(datalist, options) {
    datalist.innerHTML = options
      .slice(0, 750)
      .map(option => `<option value="${escapeHtml(option)}"></option>`)
      .join('');
  }

  function applyFilters() {
    const f = state.filters;
    const query = normalize(f.query);
    const aircraft = normalize(f.aircraft);
    const division = normalize(f.division);
    const department = normalize(f.department);

    state.filtered = state.people.filter(person => {
      if (query && !person.searchBlob.includes(query)) return false;
      if (f.shift && !person.shifts.has(f.shift)) return false;
      if (f.category && !person.categories.has(f.category)) return false;
      if (f.authGroup && !person.authGroups.has(f.authGroup)) return false;
      if (f.authType && !person.authTypes.has(f.authType)) return false;
      if (aircraft && !person.authorisations.some(item => normalize(`${item.aircraftGroup} ${item.aircraftType} ${item.additionalInfo}`).includes(aircraft))) return false;
      if (division && !normalize(person.divisionsArray.join(' | ')).includes(division)) return false;
      if (department && !normalize(person.departmentsArray.join(' | ')).includes(department)) return false;
      return true;
    });

    sortPeople();
    const maxPage = Math.max(1, Math.ceil(state.filtered.length / state.pageSize));
    if (state.page > maxPage) state.page = maxPage;
    render();
  }

  function sortPeople() {
    const collator = new Intl.Collator('tr');
    const getNumeric = value => Number(String(value).replace(/\D/g, '')) || 0;
    const sorted = [...state.filtered];

    sorted.sort((a, b) => {
      switch (state.sort) {
        case 'nameDesc':
          return collator.compare(b.staffName, a.staffName);
        case 'authDesc':
          return b.authorisations.length - a.authorisations.length || collator.compare(a.staffName, b.staffName);
        case 'authAsc':
          return a.authorisations.length - b.authorisations.length || collator.compare(a.staffName, b.staffName);
        case 'registrationAsc':
          return getNumeric(a.registrationId) - getNumeric(b.registrationId) || collator.compare(a.staffName, b.staffName);
        case 'nameAsc':
        default:
          return collator.compare(a.staffName, b.staffName);
      }
    });

    state.filtered = sorted;
  }

  function render() {
    renderKpis();
    renderCards();
    renderPagination(el.pagination);
    renderPagination(el.topPagination);
  }

  function renderKpis() {
    el.kpiPeople.textContent = formatCount(state.people.length);
    el.kpiRows.textContent = formatCount(state.rows.length);
    el.kpiVisible.textContent = formatCount(state.filtered.length);
    el.kpiSource.textContent = state.sourceFile || '-';

    const start = state.filtered.length ? ((state.page - 1) * state.pageSize) + 1 : 0;
    const end = Math.min(state.page * state.pageSize, state.filtered.length);
    el.resultInfo.textContent = `${formatCount(state.filtered.length)} personel içinden ${formatCount(start)}-${formatCount(end)} arası gösteriliyor.`;
  }

  function renderCards() {
    el.cardsContainer.innerHTML = '';

    if (!state.filtered.length) {
      el.cardsContainer.appendChild(el.emptyTemplate.content.cloneNode(true));
      return;
    }

    const start = (state.page - 1) * state.pageSize;
    const pageItems = state.filtered.slice(start, start + state.pageSize);
    el.cardsContainer.innerHTML = pageItems.map(renderPersonCard).join('');
  }

  function renderPersonCard(person) {
    const shifts = renderBadges(person.shiftsArray, 'primary', 4);
    const categories = renderBadges(person.categoriesArray, 'success', 4);
    const authGroups = renderBadges(person.authGroupsArray, 'warning', 5);
    const division = person.divisionsArray.join(' / ') || '-';
    const department = person.departmentsArray.join(' / ') || '-';
    const topGroups = renderTopList('Öne çıkan iş grupları', person.topAircraftGroups);
    const topTypes = renderTopList('Yetki tipi dağılımı', person.topAuthTypes);

    return `
      <article class="person-card">
        <div class="card-top">
          <div class="person-line">
            <div>
              <h3 class="person-name">${escapeHtml(person.staffName)}</h3>
              <span class="registration">Sicil: ${escapeHtml(person.registrationId)}</span>
            </div>
            <div class="auth-count">
              <strong>${formatCount(person.authorisations.length)}</strong>
              <span>Yetki</span>
            </div>
          </div>
          <div class="badge-row">${shifts}${categories}${authGroups}</div>
        </div>
        <div class="card-body">
          <div class="meta-grid">
            <div class="meta-box">
              <span class="meta-label">Division</span>
              <div class="meta-value">${escapeHtml(division)}</div>
            </div>
            <div class="meta-box">
              <span class="meta-label">Department</span>
              <div class="meta-value">${escapeHtml(department)}</div>
            </div>
          </div>
          <div class="top-groups">${topGroups}${topTypes}</div>
          <details class="details-block">
            <summary>Yetki Detayları (${formatCount(person.authorisations.length)})</summary>
            <div class="auth-list">${person.authorisations.map(renderAuthItem).join('')}</div>
          </details>
        </div>
      </article>
    `;
  }

  function renderBadges(values, className, limit) {
    const visible = values.slice(0, limit);
    const extra = values.length - visible.length;
    const html = visible.map(value => `<span class="badge ${className}">${escapeHtml(value)}</span>`).join('');
    return html + (extra > 0 ? `<span class="badge">+${extra}</span>` : '');
  }

  function renderTopList(title, entries) {
    if (!entries.length) return '';
    const chips = entries.map(([name, count]) => `<span class="chip">${escapeHtml(name)} · ${formatCount(count)}</span>`).join('');
    return `<strong>${escapeHtml(title)}:</strong><div class="chip-row">${chips}</div>`;
  }

  function renderAuthItem(item) {
    const left = item.aircraftType || item.aircraftGroup || 'Yetki';
    const right = [item.authorisationGroup, item.authorisationType, item.rating].filter(Boolean).join(' / ');
    const sub = [
      item.aircraftGroup && item.aircraftType && item.aircraftGroup !== item.aircraftType ? `Grup: ${item.aircraftGroup}` : '',
      item.category ? `Kategori: ${item.category}` : '',
      item.authorisationNo ? `Yetki No: ${item.authorisationNo}` : '',
      item.shift ? `Shift: ${item.shift}` : ''
    ].filter(Boolean).join(' · ');

    return `
      <div class="auth-item">
        <div class="auth-title">
          <span>${escapeHtml(left)}</span>
          <span>${escapeHtml(right || '-')}</span>
        </div>
        <div class="auth-sub">${escapeHtml(sub || '-')}</div>
        ${item.additionalInfo ? `<div class="auth-additional">${escapeHtml(item.additionalInfo)}</div>` : ''}
      </div>
    `;
  }

  function renderPagination(container) {
    const totalPages = Math.max(1, Math.ceil(state.filtered.length / state.pageSize));
    if (totalPages <= 1) {
      container.innerHTML = '';
      return;
    }

    const pages = paginationWindow(state.page, totalPages);
    const buttons = [
      `<button class="page-button" data-page="${state.page - 1}" ${state.page <= 1 ? 'disabled' : ''}>‹</button>`,
      ...pages.map(page => page === '...'
        ? `<span class="page-ellipsis">…</span>`
        : `<button class="page-button ${page === state.page ? 'active' : ''}" data-page="${page}">${page}</button>`),
      `<button class="page-button" data-page="${state.page + 1}" ${state.page >= totalPages ? 'disabled' : ''}>›</button>`
    ];

    container.innerHTML = buttons.join('');
  }

  function paginationWindow(current, total) {
    if (total <= 7) return Array.from({ length: total }, (_, index) => index + 1);
    const pages = new Set([1, total, current, current - 1, current + 1]);
    const result = [];
    let previous = 0;

    [...pages].filter(page => page >= 1 && page <= total).sort((a, b) => a - b).forEach(page => {
      if (previous && page - previous > 1) result.push('...');
      result.push(page);
      previous = page;
    });

    return result;
  }

  function updateFiltersFromInputs() {
    state.filters = {
      query: el.searchInput.value,
      shift: el.shiftFilter.value,
      category: el.categoryFilter.value,
      authGroup: el.authGroupFilter.value,
      authType: el.authTypeFilter.value,
      aircraft: el.aircraftFilter.value,
      division: el.divisionFilter.value,
      department: el.departmentFilter.value
    };
    state.sort = el.sortSelect.value;
    state.pageSize = Number(el.pageSizeSelect.value) || 24;
  }

  function handleFilterChange() {
    updateFiltersFromInputs();
    state.page = 1;
    applyFilters();
  }

  function clearFilters() {
    el.searchInput.value = '';
    el.shiftFilter.value = '';
    el.categoryFilter.value = '';
    el.authGroupFilter.value = '';
    el.authTypeFilter.value = '';
    el.aircraftFilter.value = '';
    el.divisionFilter.value = '';
    el.departmentFilter.value = '';
    el.sortSelect.value = 'nameAsc';
    handleFilterChange();
  }

  async function importExcel(file) {
    if (!file) return;
    if (!window.XLSX) {
      setStatus('Excel import için SheetJS kütüphanesi yüklenemedi. İnternet bağlantısını kontrol edin veya xlsx.full.min.js dosyasını projeye lokal ekleyin.', 'error');
      return;
    }

    try {
      setStatus(`Excel okunuyor: ${file.name}`, 'ok');
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: 'array' });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

      if (!matrix.length) throw new Error('Excel dosyasında okunabilir veri bulunamadı.');

      const rawHeaders = matrix[0].map(header => String(header || '').trim());
      const headerLookup = new Map(rawHeaders.map((header, index) => [canonicalHeader(header), index]));
      const missing = REQUIRED_HEADERS.filter(header => !headerLookup.has(canonicalHeader(header)));

      if (missing.length) {
        throw new Error(`Excel formatı uyumsuz. Eksik kolonlar: ${missing.join(', ')}`);
      }

      const rows = matrix.slice(1)
        .filter(row => row.some(cell => String(cell ?? '').trim() !== ''))
        .map(row => REQUIRED_HEADERS.map(header => cleanCell(row[headerLookup.get(canonicalHeader(header))])));

      setData({ headers: REQUIRED_HEADERS, rows, sourceFile: file.name });
    } catch (error) {
      console.error(error);
      setStatus(error.message || 'Excel import sırasında hata oluştu.', 'error');
    } finally {
      el.excelInput.value = '';
    }
  }

  function bindEvents() {
    [
      el.searchInput,
      el.shiftFilter,
      el.categoryFilter,
      el.authGroupFilter,
      el.authTypeFilter,
      el.aircraftFilter,
      el.divisionFilter,
      el.departmentFilter,
      el.sortSelect,
      el.pageSizeSelect
    ].forEach(input => {
      input.addEventListener('input', handleFilterChange);
      input.addEventListener('change', handleFilterChange);
    });

    el.clearFiltersBtn.addEventListener('click', clearFilters);
    el.resetDataBtn.addEventListener('click', () => {
      clearFilters();
      setData(window.AUTHORITY_DATA);
    });

    el.excelInput.addEventListener('change', event => importExcel(event.target.files[0]));

    [el.pagination, el.topPagination].forEach(container => {
      container.addEventListener('click', event => {
        const button = event.target.closest('[data-page]');
        if (!button || button.disabled) return;
        const page = Number(button.dataset.page);
        const totalPages = Math.max(1, Math.ceil(state.filtered.length / state.pageSize));
        state.page = Math.min(Math.max(1, page), totalPages);
        render();
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });
    });
  }

  function init() {
    bindEvents();
    try {
      if (!window.AUTHORITY_DATA) throw new Error('data.js içinde AUTHORITY_DATA bulunamadı.');
      setData(window.AUTHORITY_DATA);
    } catch (error) {
      console.error(error);
      setStatus(error.message || 'Başlangıç verisi yüklenemedi.', 'error');
    }
  }

  init();
})();
