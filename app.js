(function () {
  const STORAGE_KEY = 'b66_stock_state_v2';
  const CATALOG_KEY = 'b66_custom_catalog_v1';
  const API_KEY_STORAGE = 'b66_gemini_api_key';

  let catalog = [...(window.INITIAL_CATALOG || [])];
  try {
    const savedCustom = JSON.parse(localStorage.getItem(CATALOG_KEY) || '[]');
    if (Array.isArray(savedCustom) && savedCustom.length) {
      catalog = catalog.concat(savedCustom);
    }
  } catch (e) {}

  let state = {
    stockMap: {},       // productId -> { qty, source, rawName }
    selectedIds: [],    // array of catalog product IDs selected for client/order
    unmatchedStock: [], // items from SOH / AI not yet matched to a photo card
    salesRows: [],      // rows from Продажи
    lastUpdated: ''
  };

  try {
    const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
    if (saved) state = { ...state, ...saved };
  } catch (e) {}

  if (!Array.isArray(state.selectedIds)) state.selectedIds = [];
  const selectedSet = new Set(state.selectedIds);

  function saveState() {
    state.selectedIds = Array.from(selectedSet);
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  }

  function showToast(msg) {
    const el = document.getElementById('toast');
    el.textContent = msg;
    el.classList.add('show');
    setTimeout(() => el.classList.remove('show'), 3200);
  }

  function normalizeStr(str) {
    return String(str || '')
      .toLowerCase()
      .replace(/,/g, '.')
      .replace(/бьорн|берн/g, 'burn')
      .replace(/монстер/g, 'monster')
      .replace(/кока[\s-]*кола/g, 'cocacola')
      .replace(/фанта/g, 'fanta')
      .replace(/спрайт/g, 'sprite')
      .replace(/швепс/g, 'schweppes')
      .replace(/фьюз[\s-]*ті|fuzetea/g, 'fuzetea')
      .replace(/бонаква/g, 'bonaqua')
      .replace(/дорна/g, 'dorna')
      .replace(/оригінальний|оригінал/g, 'original')
      .replace(/негаз/g, 'still')
      .replace(/(^|\s)газ(\s|$)/g, ' sparkling ')
      .replace(/ж\/б|пэт|pet|скло|стекло|нов|new|ро|рум|пл|бг|угор|ua|\(\d+\)/g, ' ')
      .replace(/[^a-zа-яіїєґ0-9.]+/g, ' ')
      .trim();
  }

  function extractVolume(str) {
    const s = String(str || '').replace(/,/g, '.').toLowerCase();
    const m = s.match(/\b(0\.25|0\.33|0\.5|0\.75|1\.25|1\.5|1\.75|2\.0|1\s*л|2\s*л|1)\b/);
    if (!m) return '';
    return m[1].replace(/\s*л/, '').replace(/^1\.0$/, '1');
  }

  function matchCatalogProduct(rawName) {
    const normRaw = normalizeStr(rawName);
    const volRaw = extractVolume(rawName);
    let best = null;
    let bestScore = 0;

    for (const item of catalog) {
      const normItem = normalizeStr(item.name);
      const volItem = extractVolume(item.volume);
      if (volRaw && volItem && volRaw !== volItem) continue;

      const tokensItem = normItem.split(' ').filter(Boolean);
      const tokensRaw = normRaw.split(' ').filter(Boolean);
      let overlap = 0;
      for (const t of tokensItem) {
        if (tokensRaw.includes(t)) overlap++;
      }
      const score = tokensItem.length ? overlap / tokensItem.length : 0;
      if (score > bestScore && score >= 0.6) {
        bestScore = score;
        best = item;
      }
    }
    return best;
  }

  // When loading a file ('replace'), auto-select available cards (qty > 0),
  // while keeping full ability for the user to add/remove cards manually afterwards.
  // When appending ('append' from AI), add newly available cards to selection without wiping manual picks.
  function applyIncomingStock(items, mode = 'replace', sourceLabel = 'СОХ') {
    if (mode === 'replace') {
      state.stockMap = {};
      state.unmatchedStock = [];
      selectedSet.clear();
    }

    let matchedCount = 0;
    for (const entry of items) {
      const qty = Number(entry.qty) || 0;
      if (qty <= 0) continue;
      const found = matchCatalogProduct(entry.name);
      if (found) {
        const prev = state.stockMap[found.id]?.qty || 0;
        const nextQty = mode === 'append' ? prev + qty : qty;
        state.stockMap[found.id] = {
          qty: nextQty,
          source: sourceLabel,
          rawName: entry.name
        };
        if (nextQty > 0) {
          selectedSet.add(found.id);
        }
        matchedCount++;
      } else {
        const existingIdx = state.unmatchedStock.findIndex(u => normalizeStr(u.name) === normalizeStr(entry.name));
        if (existingIdx >= 0 && mode === 'append') {
          state.unmatchedStock[existingIdx].qty += qty;
        } else if (existingIdx >= 0) {
          state.unmatchedStock[existingIdx].qty = qty;
        } else {
          state.unmatchedStock.push({
            id: 'dyn_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6),
            category: 'Без фото',
            name: entry.name,
            volume: extractVolume(entry.name) || '',
            qty,
            source: sourceLabel
          });
        }
      }
    }

    state.lastUpdated = new Date().toLocaleString('uk-UA');
    saveState();
    renderAll();
    showToast(`Оновлено (${sourceLabel}): відмічено ${matchedCount} позицій (можна змінити вручну)`);
  }

  // Parse Excel
  document.getElementById('excelInput').addEventListener('change', async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const data = await file.arrayBuffer();
    const wb = XLSX.read(data, { type: 'array' });

    let stockItems = [];
    let foundSOH = false;

    const sohSheetName = wb.SheetNames.find(n => n.trim().toUpperCase() === 'СОХ');
    if (sohSheetName) {
      foundSOH = true;
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sohSheetName], { header: 1, defval: '' });
      let nameCol = -1, qtyCol = -1;
      for (let r = 0; r < Math.min(15, rows.length); r++) {
        rows[r].forEach((cell, idx) => {
          const val = String(cell).toLowerCase();
          if (val.includes('номенклатура') || val.includes('товар')) nameCol = idx;
          if (val.includes('остатки сох') || val.includes('остаток') || val.includes('залишок')) qtyCol = idx;
        });
        if (nameCol !== -1 && qtyCol !== -1) {
          for (let i = r + 1; i < rows.length; i++) {
            const n = String(rows[i][nameCol] || '').trim();
            const q = parseFloat(String(rows[i][qtyCol] || '0').replace(',', '.'));
            if (n && q > 0) stockItems.push({ name: n, qty: q });
          }
          break;
        }
      }
    } else {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
      for (let r = 0; r < rows.length; r++) {
        const texts = rows[r].filter(c => typeof c === 'string' && c.trim().length > 3);
        const nums = rows[r].filter(c => typeof c === 'number' && c > 0);
        if (texts.length && nums.length) {
          stockItems.push({ name: texts[texts.length - 1].trim(), qty: nums[nums.length - 1] });
        }
      }
    }

    const salesSheetName = wb.SheetNames.find(n => n.trim().toLowerCase().startsWith('продаж'));
    if (salesSheetName) {
      const sRows = XLSX.utils.sheet_to_json(wb.Sheets[salesSheetName], { defval: '' });
      state.salesRows = sRows.map(r => ({
        date: r['DATE'] || r['Дата'] || '',
        asm: String(r['ASM'] || r['Команда'] || '').trim().toUpperCase(),
        bd: String(r['BD'] || r['Маршрут'] || r['Торговый'] || '').trim(),
        code: String(r['CODE'] || r['Код'] || '').trim(),
        name: String(r['NAME'] || r['Точка'] || '').trim(),
        address: String(r['ADDRESS'] || r['Адрес'] || '').trim(),
        total: Number(r['TOTAL'] || r['Упаковок'] || 0),
        sum: Number(r['SUM'] || r['Сумма'] || 0),
        expeditor: String(r['Экспедитор'] || '').trim(),
        expeditorPhone: String(r['ЭкспедиторКонтакты'] || '').trim(),
        driver: String(r['Водитель'] || '').trim(),
        driverPhone: String(r['ВодительКонтакты'] || '').trim()
      })).filter(r => r.name || r.address);
    }

    if (stockItems.length) {
      applyIncomingStock(stockItems, 'replace', foundSOH ? 'СОХ' : 'Файл залишків');
    } else if (state.salesRows.length) {
      saveState();
      renderAll();
      showToast('Завантажено маршрути продажів');
    } else {
      showToast('Не вдалося знайти дані у файлі');
    }
    e.target.value = '';
  });

  // AI Photo / PDF Lunch Arrival
  document.getElementById('aiMediaInput').addEventListener('change', async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    const apiKey = localStorage.getItem(API_KEY_STORAGE) || '';
    if (!apiKey) {
      showToast('Спочатку вкажіть Gemini API Key у вкладці «ШІ та База фото»');
      e.target.value = '';
      return;
    }

    showToast('ШІ розпізнає фото/PDF доприходу...');
    const allParsed = [];

    for (const file of files) {
      const base64 = await new Promise((res) => {
        const reader = new FileReader();
        reader.onload = () => res(reader.result.split(',')[1]);
        reader.readAsDataURL(file);
      });

      const prompt = `Ти помічник торгового представника. На зображенні або в PDF — накладна, таблиця або рукописний список доприходу напоїв. Витягни всі товари та їх кількість. Поверни ТІЛЬКИ валідний JSON масив без markdown-обгорток у форматі: [{"name": "Назва товару з об'ємом", "qty": 10}].`;

      try {
        const resp = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${encodeURIComponent(apiKey)}`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            contents: [{
              parts: [
                { text: prompt },
                { inline_data: { mime_type: file.type || 'image/jpeg', data: base64 } }
              ]
            }]
          })
        });
        const json = await resp.json();
        const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text || '[]';
        const cleanJson = rawText.replace(/```json|```/g, '').trim();
        const parsed = JSON.parse(cleanJson);
        if (Array.isArray(parsed)) allParsed.push(...parsed);
      } catch (err) {
        console.error(err);
        showToast('Помилка розпізнавання файлу: ' + file.name);
      }
    }

    if (allParsed.length) {
      applyIncomingStock(allParsed, 'append', 'Обід (ШІ)');
    }
    e.target.value = '';
  });

  // Clear all stock
  document.getElementById('clearStockBtn').addEventListener('click', () => {
    state.stockMap = {};
    state.unmatchedStock = [];
    selectedSet.clear();
    state.lastUpdated = 'Залишки очищено';
    saveState();
    renderAll();
    showToast('Усі залишки та вибір очищено');
  });

  // Print / Save PDF for Client: prints selected cards if any selected, otherwise available cards
  document.getElementById('printClientBtn').addEventListener('click', () => {
    const cards = Array.from(document.querySelectorAll('#catalogGrid .product-card'));
    const hasSelected = selectedSet.size > 0;
    cards.forEach(card => {
      const id = card.dataset.id;
      const isAvail = card.dataset.avail === '1';
      const include = hasSelected ? selectedSet.has(id) : isAvail;
      card.classList.toggle('print-included', include);
    });
    document.getElementById('printDateLabel').textContent = 'Станом на ' + new Date().toLocaleDateString('uk-UA');
    window.print();
  });

  // Selection bulk buttons
  document.getElementById('selectAvailableBtn').addEventListener('click', () => {
    selectedSet.clear();
    for (const item of catalog) {
      if ((state.stockMap[item.id]?.qty || 0) > 0) {
        selectedSet.add(item.id);
      }
    }
    saveState();
    renderCatalog();
    showToast(`Обрано наявні картки (${selectedSet.size})`);
  });

  document.getElementById('selectAllVisibleBtn').addEventListener('click', () => {
    document.querySelectorAll('#catalogGrid .product-card').forEach(card => {
      if (card.dataset.id) selectedSet.add(card.dataset.id);
    });
    saveState();
    renderCatalog();
    showToast(`Обрано видимі картки (${selectedSet.size})`);
  });

  document.getElementById('clearSelectionBtn').addEventListener('click', () => {
    selectedSet.clear();
    saveState();
    renderCatalog();
    showToast('Вибір знято');
  });

  document.getElementById('clearUnmatchedBtn').addEventListener('click', () => {
    state.unmatchedStock = [];
    saveState();
    renderUnmatched();
    showToast('Список позицій без фото очищено');
  });

  // Tabs switching
  document.querySelectorAll('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
      document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
      btn.classList.add('active');
      document.getElementById('tab-' + btn.dataset.tab).classList.add('active');
    });
  });

  // Settings
  const savedKey = localStorage.getItem(API_KEY_STORAGE) || '';
  document.getElementById('geminiApiKey').value = savedKey;
  document.getElementById('saveKeyBtn').addEventListener('click', () => {
    localStorage.setItem(API_KEY_STORAGE, document.getElementById('geminiApiKey').value.trim());
    showToast('API ключ збережено');
  });

  document.getElementById('addCardBtn').addEventListener('click', async () => {
    const name = document.getElementById('newCardName').value.trim();
    const volume = document.getElementById('newCardVolume').value.trim();
    const category = document.getElementById('newCardCategory').value.trim() || 'Інше';
    const imgFile = document.getElementById('newCardImage').files[0];
    if (!name) return showToast('Введіть назву товару');

    let image = '';
    if (imgFile) {
      image = await new Promise((res) => {
        const r = new FileReader();
        r.onload = () => res(r.result);
        r.readAsDataURL(imgFile);
      });
    }

    const newCard = { id: 'custom_' + Date.now(), category, name, volume, image };
    catalog.push(newCard);
    const customList = JSON.parse(localStorage.getItem(CATALOG_KEY) || '[]');
    customList.push(newCard);
    localStorage.setItem(CATALOG_KEY, JSON.stringify(customList));

    document.getElementById('newCardName').value = '';
    document.getElementById('newCardVolume').value = '';
    renderAll();
    showToast('Картку додано в каталог');
  });

  // Filters listeners
  ['searchStock', 'categoryFilter', 'onlyAvailableToggle', 'onlySelectedToggle'].forEach(id => {
    document.getElementById(id).addEventListener('input', renderCatalog);
    document.getElementById(id).addEventListener('change', renderCatalog);
  });
  ['teamSelect', 'routeSelect', 'searchTT'].forEach(id => {
    document.getElementById(id).addEventListener('input', renderRoutes);
    document.getElementById(id).addEventListener('change', renderRoutes);
  });

  function renderUnmatched() {
    const section = document.getElementById('unmatchedSection');
    const list = document.getElementById('unmatchedList');
    const countEl = document.getElementById('unmatchedCount');

    if (!state.unmatchedStock.length) {
      section.style.display = 'none';
      list.innerHTML = '';
      return;
    }

    section.style.display = 'block';
    countEl.textContent = String(state.unmatchedStock.length);

    list.innerHTML = state.unmatchedStock.map((u, idx) => `
      <div class="unmatched-row">
        <div class="unmatched-meta">
          <span>${u.name}</span>
          ${u.volume ? `<span class="muted">(${u.volume})</span>` : ''}
        </div>
        <div class="unmatched-meta">
          <span class="unmatched-qty">${u.qty} уп.</span>
          <button type="button" class="btn-mini" data-unmatched-idx="${idx}">Прибрати</button>
        </div>
      </div>
    `).join('');

    list.querySelectorAll('button[data-unmatched-idx]').forEach(btn => {
      btn.addEventListener('click', (ev) => {
        ev.stopPropagation();
        const i = Number(btn.dataset.unmatchedIdx);
        state.unmatchedStock.splice(i, 1);
        saveState();
        renderUnmatched();
      });
    });
  }

  function renderCatalog() {
    const grid = document.getElementById('catalogGrid');
    const query = document.getElementById('searchStock').value.toLowerCase().trim();
    const catFilter = document.getElementById('categoryFilter').value;
    const onlyAvail = document.getElementById('onlyAvailableToggle').checked;
    const onlySel = document.getElementById('onlySelectedToggle').checked;
    const hasAnyStockData = Object.keys(state.stockMap).length > 0;

    const itemsWithStock = catalog.map(c => ({
      ...c,
      qty: state.stockMap[c.id]?.qty || 0,
      selected: selectedSet.has(c.id)
    }));

    const cats = Array.from(new Set(itemsWithStock.map(i => i.category)));
    const catSelect = document.getElementById('categoryFilter');
    const prevCat = catSelect.value;
    catSelect.innerHTML = '<option value="ALL">Усі категорії</option>' +
      cats.map(c => `<option value="${c}">${c}</option>`).join('');
    if (cats.includes(prevCat)) catSelect.value = prevCat;

    const filtered = itemsWithStock.filter(item => {
      if (catFilter !== 'ALL' && item.category !== catFilter) return false;
      if (query && !(`${item.name} ${item.volume}`).toLowerCase().includes(query)) return false;
      if (onlyAvail && hasAnyStockData && item.qty <= 0) return false;
      if (onlySel && !item.selected) return false;
      return true;
    });

    document.getElementById('selectedCounter').textContent = `Обрано: ${selectedSet.size}`;
    document.getElementById('stockCounter').textContent = `Позицій: ${filtered.length}`;

    const grouped = {};
    for (const item of filtered) {
      grouped[item.category] = grouped[item.category] || [];
      grouped[item.category].push(item);
    }

    grid.innerHTML = Object.entries(grouped).map(([cat, items]) => `
      <div class="category-section">
        <div class="category-title">${cat}</div>
        <div class="cards-row">
          ${items.map(it => {
            const isAvail = it.qty > 0;
            return `
              <div class="product-card ${it.selected ? 'selected' : ''} ${hasAnyStockData && !isAvail ? 'out-of-stock' : ''}"
                   data-id="${it.id}"
                   data-avail="${isAvail ? '1' : '0'}">
                <span class="select-box no-print">${it.selected ? '✓' : ''}</span>
                ${hasAnyStockData ? `<span class="internal-stock-badge no-print">${it.qty} уп.</span>` : ''}
                ${it.image
                  ? `<img src="${it.image}" alt="${it.name}" />`
                  : `<div style="height:105px;margin-top:14px;display:flex;align-items:center;justify-content:center;color:#94a3b8;font-size:0.82rem;">Без фото</div>`}
                <div class="product-name">${it.name}</div>
                <div class="product-vol">${it.volume}</div>
              </div>
            `;
          }).join('')}
        </div>
      </div>
    `).join('') || '<p class="muted">Немає товарів за обраним фільтром.</p>';

    grid.querySelectorAll('.product-card').forEach(card => {
      card.addEventListener('click', () => {
        const id = card.dataset.id;
        if (!id) return;
        if (selectedSet.has(id)) {
          selectedSet.delete(id);
        } else {
          selectedSet.add(id);
        }
        saveState();
        renderCatalog();
      });
    });

    renderUnmatched();
  }

  function renderRoutes() {
    const teamSel = document.getElementById('teamSelect');
    const routeSel = document.getElementById('routeSelect');
    const search = document.getElementById('searchTT').value.toLowerCase().trim();

    const teams = Array.from(new Set(['B66', ...state.salesRows.map(r => r.asm === 'В66' ? 'B66' : r.asm).filter(Boolean)]));
    const curTeam = teamSel.value || 'B66';
    teamSel.innerHTML = teams.map(t => `<option value="${t}" ${t === curTeam ? 'selected' : ''}>${t}</option>`).join('');

    const teamRows = state.salesRows.filter(r => {
      const normAsm = r.asm === 'В66' ? 'B66' : r.asm;
      return normAsm === curTeam;
    });

    const routes = Array.from(new Set(teamRows.map(r => r.bd).filter(Boolean))).sort();
    const curRoute = routeSel.value || 'ALL';
    routeSel.innerHTML = `<option value="ALL">Усі маршрути ${curTeam} (${routes.length})</option>` +
      routes.map(rt => `<option value="${rt}" ${rt === curRoute ? 'selected' : ''}>Маршрут ${rt}</option>`).join('');

    const filteredTT = teamRows.filter(r => {
      if (curRoute !== 'ALL' && r.bd !== curRoute) return false;
      if (search && !(`${r.name} ${r.address} ${r.expeditor} ${r.driver}`).toLowerCase().includes(search)) return false;
      return true;
    });

    const totalPacks = filteredTT.reduce((acc, r) => acc + r.total, 0);
    const totalSum = filteredTT.reduce((acc, r) => acc + r.sum, 0);

    document.getElementById('routeSummary').innerHTML = `
      <div class="stat-box"><div class="val">${filteredTT.length}</div><div class="lbl">Виїхало ТТ</div></div>
      <div class="stat-box"><div class="val">${totalPacks} уп.</div><div class="lbl">Всього упаковок</div></div>
      <div class="stat-box"><div class="val">${totalSum.toFixed(2)} грн</div><div class="lbl">Сума продажів</div></div>
    `;

    document.getElementById('ttList').innerHTML = filteredTT.map(r => `
      <div class="tt-card">
        <div class="tt-header">
          <div class="tt-name">${r.name}</div>
          <span class="tt-route-pill">${r.bd}</span>
        </div>
        <div class="tt-addr">📍 ${r.address}</div>
        <div class="tt-metrics">
          <span>📦 Упаковок: <strong>${r.total}</strong></span>
          <span>📅 ${r.date}</span>
        </div>
        <div class="tt-crew">
          <div>🚚 Водій: <strong>${r.driver || '—'}</strong> ${r.driverPhone ? `(${r.driverPhone})` : ''}</div>
          <div>📋 Експедитор: <strong>${r.expeditor || '—'}</strong> ${r.expeditorPhone ? `(${r.expeditorPhone})` : ''}</div>
        </div>
      </div>
    `).join('') || '<p class="muted">Завантажте ЗВІТ.xlsx, щоб побачити виїзди ТТ по маршрутах B66.</p>';
  }

  function renderAll() {
    document.getElementById('statusDate').textContent = state.lastUpdated
      ? `Оновлено: ${state.lastUpdated}`
      : `Готово до роботи (${catalog.length} карток у базі)`;
    renderCatalog();
    renderRoutes();
  }

  renderAll();
})();
