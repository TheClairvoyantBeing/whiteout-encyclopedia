/* ==========================================================================
   Whiteout Survival — Power BI Interactive Dashboard Reactive Application Engine
   ========================================================================== */

(function () {
  'use strict';

  // Global State
  const state = {
    activeTab: 'overview',
    selectedTree: 'All',
    selectedTier: 'All',
    searchQuery: '',
    cardStates: {}, // cardId -> { selected: boolean, currentLevel: 0, targetLevel: max }
    buildingStates: {}, // bldId -> { currentLevel: 0, targetLevel: max }
    petStates: {}, // petName -> { currentLevel: 0, targetLevel: 100 }
    targetPlan: [], // Array of plan items
    charts: {
      resourceDonut: null,
      treeBars: null,
      costCurve: null
    }
  };

  // Helper formatting numbers (e.g., 1,500,000 -> 1.5M or with commas)
  function formatNum(num) {
    if (!num || isNaN(num)) return '0';
    return Number(num).toLocaleString('en-US');
  }

  function formatShortNum(num) {
    if (!num || isNaN(num)) return '0';
    const n = Number(num);
    if (n >= 1e9) return (n / 1e9).toFixed(2) + 'B';
    if (n >= 1e6) return (n / 1e6).toFixed(1) + 'M';
    if (n >= 1e3) return (n / 1e3).toFixed(1) + 'K';
    return n.toString();
  }

  // Initialize Application
  function init() {
    if (!window.GAME_DATA) {
      console.error('Game data not found!');
      return;
    }

    initState();
    renderTreeSlicers();
    renderOverview();
    renderResearchCards();
    renderBuildings();
    renderGears();
    renderPets();
    renderHeroes();
    renderItemsAndEvents();
    setupEventListeners();
    updateExecutiveKPIs();
    initCharts();
  }

  // Initialize Default States for Cards, Buildings, Pets
  function initState() {
    window.GAME_DATA.cards.forEach((c) => {
      state.cardStates[c.id] = {
        selected: false,
        currentLevel: 0,
        targetLevel: c.max_level
      };
    });

    window.GAME_DATA.buildings.forEach((b) => {
      state.buildingStates[b.id] = {
        currentLevel: 0,
        targetLevel: b.max_level
      };
    });

    window.GAME_DATA.pets.forEach((p) => {
      state.petStates[p.name] = {
        currentLevel: 0,
        targetLevel: p.max_level || 100
      };
    });
  }

  // Render Technology Tree & Tier Slicer Ribbon
  function renderTreeSlicers() {
    const treesContainer = document.getElementById('tree-slicers');
    if (!treesContainer) return;

    const trees = ['All', ...window.GAME_DATA.trees.map((t) => t.name)];
    treesContainer.innerHTML = trees
      .map(
        (t) =>
          `<button class="slicer-pill ${state.selectedTree === t ? 'active' : ''}" data-tree="${t}">${t}</button>`
      )
      .join('');

    // Tier slicers
    const tiersContainer = document.getElementById('tier-slicers');
    if (!tiersContainer) return;

    const tiers = ['All', 'Tier 1', 'Tier 2', 'Tier 3', 'Tier 4', 'Tier 5', 'Tier 6', 'Tier 7', 'Tier 8'];
    tiersContainer.innerHTML = tiers
      .map(
        (t) =>
          `<button class="slicer-pill tier-pill ${state.selectedTier === t ? 'active' : ''}" data-tier="${t}">${t}</button>`
      )
      .join('');
  }

  // Calculate Incremental Resource Costs for a Card between currentLevel and targetLevel
  function calculateCardDeltaCosts(card, fromLvl, toLvl) {
    const delta = {};
    card.resources.forEach((r) => (delta[r] = 0));

    card.levels.forEach((lvlObj) => {
      const lNum = Number(lvlObj.level);
      if (lNum > fromLvl && lNum <= toLvl) {
        for (const [rname, cost] of Object.entries(lvlObj.costs)) {
          delta[rname] = (delta[rname] || 0) + (cost || 0);
        }
      }
    });
    return delta;
  }

  // Update Executive KPI Tiles based on current active view/filters
  function updateExecutiveKPIs() {
    let filteredCards = getFilteredCards();
    
    // Check if any card has individual checkbox selected
    const selectedCards = filteredCards.filter((c) => state.cardStates[c.id].selected);
    const targetPool = selectedCards.length > 0 ? selectedCards : filteredCards;

    const totals = {
      Meat: 0,
      Wood: 0,
      Coal: 0,
      Iron: 0,
      Steel: 0,
      'Fire Crystal': 0,
      'Refined Fire Crystal': 0,
      'Refined Fire Shards': 0
    };

    targetPool.forEach((card) => {
      const cState = state.cardStates[card.id];
      const delta = calculateCardDeltaCosts(card, cState.currentLevel, cState.targetLevel);
      for (const [r, val] of Object.entries(delta)) {
        if (totals[r] !== undefined) {
          totals[r] += val;
        }
      }
    });

    // Update DOM KPI elements
    const kpiElements = {
      'kpi-meat': totals.Meat,
      'kpi-wood': totals.Wood,
      'kpi-coal': totals.Coal,
      'kpi-iron': totals.Iron,
      'kpi-steel': totals.Steel,
      'kpi-fc': totals['Fire Crystal'],
      'kpi-rfc': totals['Refined Fire Crystal'],
      'kpi-shards': totals['Refined Fire Shards']
    };

    for (const [id, val] of Object.entries(kpiElements)) {
      const el = document.getElementById(id);
      if (el) {
        el.innerText = formatShortNum(val);
        el.title = `Exact Total: ${formatNum(val)}`;
      }
    }

    // Update Charts
    updateCharts(totals, targetPool);
  }

  // Get currently filtered cards based on Slicers & Search
  function getFilteredCards() {
    return window.GAME_DATA.cards.filter((card) => {
      const matchTree = state.selectedTree === 'All' || card.tree === state.selectedTree;
      const matchTier = state.selectedTier === 'All' || card.tier.toLowerCase().includes(state.selectedTier.toLowerCase());
      const matchSearch =
        !state.searchQuery ||
        card.name.toLowerCase().includes(state.searchQuery.toLowerCase()) ||
        card.tree.toLowerCase().includes(state.searchQuery.toLowerCase());
      return matchTree && matchTier && matchSearch;
    });
  }

  // Render Research & Technologies Matrix
  function renderResearchCards() {
    const container = document.getElementById('research-cards-grid');
    if (!container) return;

    const cards = getFilteredCards();
    const statsEl = document.getElementById('matrix-card-count');
    if (statsEl) statsEl.innerText = `${cards.length} Cards Displayed`;

    if (cards.length === 0) {
      container.innerHTML = `
        <div style="grid-column: 1/-1; text-align: center; padding: 3rem; color: var(--text-muted);">
          <h3>No research cards found matching current filters</h3>
          <p>Try resetting the slicers or clearing search query.</p>
        </div>
      `;
      return;
    }

    container.innerHTML = cards
      .map((card) => {
        const cState = state.cardStates[card.id];
        const delta = calculateCardDeltaCosts(card, cState.currentLevel, cState.targetLevel);

        const costChips = Object.entries(delta)
          .filter(([_, val]) => val > 0)
          .map(
            ([rname, val]) => `
            <div class="cost-chip">
              <span class="cost-chip-label">${rname}:</span>
              <span class="cost-chip-val">${formatShortNum(val)}</span>
            </div>
          `
          )
          .join('');

        return `
        <div class="card-item ${cState.selected ? 'selected' : ''}" id="card-card-${card.id}">
          <div>
            <div class="card-item-top">
              <div>
                <div class="card-badge-row">
                  <span class="badge badge-tree">${card.tree}</span>
                  <span class="badge badge-tier">${card.tier}</span>
                </div>
                <h3 class="card-title">${card.name}</h3>
              </div>
              <input type="checkbox" class="card-checkbox" data-card-id="${card.id}" ${cState.selected ? 'checked' : ''}>
            </div>

            <!-- Level Range Slider -->
            <div class="level-slider-container">
              <div class="slider-labels-row">
                <span>Current: <span class="slider-val-highlight" id="lbl-curr-${card.id}">Lv ${cState.currentLevel}</span></span>
                <span>Target: <span class="slider-val-highlight" id="lbl-targ-${card.id}">Lv ${cState.targetLevel}</span></span>
              </div>
              <div class="range-slider-wrap">
                <input type="range" class="custom-range card-level-slider" 
                       data-card-id="${card.id}" min="0" max="${card.max_level}" 
                       value="${cState.targetLevel}">
              </div>
            </div>

            <!-- Incremental Cost Chips -->
            <div class="card-cost-chips" id="chips-${card.id}">
              ${costChips || '<span style="font-size:0.75rem; color:var(--text-dark);">0 Resources (Max level reached)</span>'}
            </div>
          </div>

          <div class="card-footer-btns">
            <button class="btn-card-details" data-card-id="${card.id}">View Level Table →</button>
            <button class="btn-add-plan" data-card-id="${card.id}">+ Add to Plan</button>
          </div>
        </div>
      `;
      })
      .join('');
  }

  // Render Buildings Construction Planner
  function renderBuildings() {
    const container = document.getElementById('buildings-grid');
    if (!container) return;

    container.innerHTML = window.GAME_DATA.buildings
      .map((b) => {
        const bState = state.buildingStates[b.id];
        return `
        <div class="bld-card">
          <div class="bld-header">
            <div class="bld-icon">🏛️</div>
            <div>
              <h3 class="bld-name">${b.name}</h3>
              <span class="bld-max-lvl">Max Level: ${b.max_level} Stages</span>
            </div>
          </div>

          <div class="level-slider-container">
            <div class="slider-labels-row">
              <span>Target Level: <span class="slider-val-highlight" id="lbl-bld-${b.id}">Level ${bState.targetLevel}</span></span>
            </div>
            <input type="range" class="custom-range bld-slider" data-bld-id="${b.id}" min="1" max="${b.max_level}" value="${bState.targetLevel}">
          </div>

          <div class="card-cost-chips" id="bld-chips-${b.id}">
            ${Object.entries(b.total_costs)
              .map(([r, v]) => `<div class="cost-chip"><span class="cost-chip-label">${r}:</span><span class="cost-chip-val">${formatShortNum(v)}</span></div>`)
              .join('')}
          </div>

          <div class="card-footer-btns">
            <button class="btn-add-plan" data-bld-add="${b.id}">+ Add Building Goal</button>
          </div>
        </div>
      `;
      })
      .join('');
  }

  // Render Gears & Charms Laboratory
  function renderGears() {
    const cgBody = document.getElementById('chief-gear-table-body');
    if (cgBody) {
      cgBody.innerHTML = window.GAME_DATA.chief_gear
        .slice(0, 30) // sample first 30 for high performance
        .map(
          (g) => `
          <tr>
            <td><strong>${g.tier}</strong></td>
            <td>${g.stars}</td>
            <td>${g.stage}</td>
            <td>${formatNum(g.alloy)}</td>
            <td>${formatNum(g.cloth)}</td>
            <td>${formatNum(g.plans)}</td>
            <td>${g.capacity}</td>
            <td>${g.stat}</td>
            <td><strong>${formatNum(g.power)}</strong></td>
          </tr>
        `
        )
        .join('');
    }

    const ccBody = document.getElementById('chief-charms-table-body');
    if (ccBody) {
      ccBody.innerHTML = window.GAME_DATA.chief_charms
        .slice(0, 25)
        .map(
          (c) => `
          <tr>
            <td><strong>${c.level}</strong></td>
            <td>${c.stage}</td>
            <td>${formatNum(c.guides)}</td>
            <td>${formatNum(c.designs)}</td>
            <td>${c.stat}</td>
            <td><strong>${formatNum(c.power)}</strong></td>
          </tr>
        `
        )
        .join('');
    }

    const hgBody = document.getElementById('hero-mastery-table-body');
    if (hgBody) {
      hgBody.innerHTML = window.GAME_DATA.hero_mastery
        .map(
          (m) => `
          <tr>
            <td><strong>${m.level}</strong></td>
            <td>${m.stage}</td>
            <td><strong>${formatNum(m.stones)}</strong></td>
            <td>${m.stat}</td>
          </tr>
        `
        )
        .join('');
    }
  }

  // Render Pets Sanctuary
  function renderPets() {
    const container = document.getElementById('pets-grid');
    if (!container) return;

    container.innerHTML = window.GAME_DATA.pets
      .map(
        (p) => `
        <div class="bld-card">
          <div class="bld-header">
            <div class="bld-icon">🦁</div>
            <div>
              <h3 class="bld-name">${p.name}</h3>
              <span class="bld-max-lvl">Levels: 1 → ${p.max_level}</span>
            </div>
          </div>

          <div class="card-cost-chips">
            <div class="cost-chip" style="border-color: var(--res-food);"><span class="cost-chip-label">Pet Food:</span><span class="cost-chip-val">${formatShortNum(p.total_food)}</span></div>
            <div class="cost-chip" style="border-color: var(--color-purple);"><span class="cost-chip-label">Stones:</span><span class="cost-chip-val">${formatShortNum(p.total_stones)}</span></div>
          </div>

          <div class="card-footer-btns">
            <button class="btn-add-plan" data-pet-add="${p.name}">+ Add Pet to Target Plan</button>
          </div>
        </div>
      `
      )
      .join('');
  }

  // Render Heroes Roster & Codex
  function renderHeroes() {
    const container = document.getElementById('heroes-grid');
    if (!container) return;

    container.innerHTML = window.GAME_DATA.heroes
      .map((h) => {
        const rarityClass = h.rarity === 'SSR' ? 'hero-ssr' : h.rarity === 'SR' ? 'hero-sr' : 'hero-rare';
        return `
        <div class="hero-card ${rarityClass}">
          <div class="hero-avatar">👑</div>
          <h4 class="hero-name">${h.name}</h4>
          <div class="hero-meta">
            <span class="badge ${h.rarity === 'SSR' ? 'badge-tier' : 'badge-tree'}">${h.rarity}</span> • ${h.troop_type} • ${h.generation}
          </div>
        </div>
      `;
      })
      .join('');
  }

  // Render Items & Events Catalog
  function renderItemsAndEvents() {
    const evBody = document.getElementById('events-table-body');
    if (evBody) {
      evBody.innerHTML = window.GAME_DATA.events
        .map(
          (e) => `
          <tr>
            <td><strong>${e.name}</strong></td>
            <td><span class="badge badge-tree">${e.category}</span></td>
            <td>${e.url ? `<a href="${e.url}" target="_blank" style="color:var(--color-primary);">Open Wiki Guide ↗</a>` : 'In-game Event'}</td>
          </tr>
        `
        )
        .join('');
    }
  }

  // Render Overview Visual Dashboard (Chart.js)
  function renderOverview() {
    // Overview will hold summary chart cards and quick actions
  }

  function initCharts() {
    const donutCtx = document.getElementById('resourceDonutChart');
    const treeCtx = document.getElementById('treeBarChart');

    if (donutCtx && typeof Chart !== 'undefined') {
      state.charts.resourceDonut = new Chart(donutCtx, {
        type: 'doughnut',
        data: {
          labels: ['Meat', 'Wood', 'Coal', 'Iron', 'Steel', 'Fire Crystal', 'Refined FC', 'Refined Shards'],
          datasets: [
            {
              data: [1, 1, 1, 1, 1, 1, 1, 1],
              backgroundColor: [
                '#f87171',
                '#4ade80',
                '#9ca3af',
                '#60a5fa',
                '#e879f9',
                '#fb923c',
                '#f43f5e',
                '#a78bfa'
              ],
              borderWidth: 0
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: {
              position: 'right',
              labels: { color: '#94a3b8', boxWidth: 12, font: { family: 'Outfit', size: 11 } }
            }
          }
        }
      });
    }

    if (treeCtx && typeof Chart !== 'undefined') {
      const treeNames = window.GAME_DATA.trees.map((t) => t.name);
      state.charts.treeBars = new Chart(treeCtx, {
        type: 'bar',
        data: {
          labels: treeNames,
          datasets: [
            {
              label: 'Cards Count',
              data: window.GAME_DATA.trees.map((t) => t.card_count),
              backgroundColor: 'rgba(56, 189, 248, 0.7)',
              borderRadius: 6
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { display: false }
          },
          scales: {
            x: {
              ticks: { color: '#94a3b8', font: { family: 'Outfit', size: 10 } },
              grid: { display: false }
            },
            y: {
              ticks: { color: '#94a3b8' },
              grid: { color: 'rgba(148, 163, 184, 0.1)' }
            }
          }
        }
      });
    }
  }

  function updateCharts(totals, targetCards) {
    if (state.charts.resourceDonut) {
      const values = [
        totals.Meat,
        totals.Wood,
        totals.Coal,
        totals.Iron,
        totals.Steel,
        totals['Fire Crystal'],
        totals['Refined Fire Crystal'],
        totals['Refined Fire Shards']
      ];
      // if all zeros, fallback
      const hasVal = values.some((v) => v > 0);
      state.charts.resourceDonut.data.datasets[0].data = hasVal ? values : [1, 1, 1, 1, 1, 1, 1, 1];
      state.charts.resourceDonut.update();
    }
  }

  // Setup Event Listeners
  function setupEventListeners() {
    // Navigation Tabs
    document.querySelectorAll('.nav-tab').forEach((tab) => {
      tab.addEventListener('click', (e) => {
        const targetTab = tab.getAttribute('data-tab');
        document.querySelectorAll('.nav-tab').forEach((t) => t.classList.remove('active'));
        document.querySelectorAll('.tab-pane').forEach((p) => p.classList.remove('active'));

        tab.classList.add('active');
        const pane = document.getElementById(`pane-${targetTab}`);
        if (pane) pane.classList.add('active');
        state.activeTab = targetTab;
      });
    });

    // Tree Slicer Pills
    document.getElementById('tree-slicers')?.addEventListener('click', (e) => {
      const pill = e.target.closest('.slicer-pill');
      if (!pill) return;
      document.querySelectorAll('#tree-slicers .slicer-pill').forEach((p) => p.classList.remove('active'));
      pill.classList.add('active');
      state.selectedTree = pill.getAttribute('data-tree');
      renderResearchCards();
      updateExecutiveKPIs();
    });

    // Tier Slicer Pills
    document.getElementById('tier-slicers')?.addEventListener('click', (e) => {
      const pill = e.target.closest('.slicer-pill');
      if (!pill) return;
      document.querySelectorAll('#tier-slicers .slicer-pill').forEach((p) => p.classList.remove('active'));
      pill.classList.add('active');
      state.selectedTier = pill.getAttribute('data-tier');
      renderResearchCards();
      updateExecutiveKPIs();
    });

    // Global Search with instant reaction
    document.getElementById('global-search')?.addEventListener('input', (e) => {
      state.searchQuery = e.target.value.trim();
      renderResearchCards();
      updateExecutiveKPIs();
    });

    // Card Level Slider & Checkbox Delegation
    document.getElementById('research-cards-grid')?.addEventListener('input', (e) => {
      if (e.target.classList.contains('card-level-slider')) {
        const cardId = e.target.getAttribute('data-card-id');
        const val = Number(e.target.value);
        state.cardStates[cardId].targetLevel = val;

        const lbl = document.getElementById(`lbl-targ-${cardId}`);
        if (lbl) lbl.innerText = `Lv ${val}`;

        const card = window.GAME_DATA.cards.find((c) => c.id === cardId);
        if (card) {
          const delta = calculateCardDeltaCosts(card, state.cardStates[cardId].currentLevel, val);
          const chipsEl = document.getElementById(`chips-${cardId}`);
          if (chipsEl) {
            const chipsHtml = Object.entries(delta)
              .filter(([_, v]) => v > 0)
              .map(([r, v]) => `<div class="cost-chip"><span class="cost-chip-label">${r}:</span><span class="cost-chip-val">${formatShortNum(v)}</span></div>`)
              .join('');
            chipsEl.innerHTML = chipsHtml || '<span style="font-size:0.75rem; color:var(--text-dark);">0 Resources</span>';
          }
        }
        updateExecutiveKPIs();
      }
    });

    // Card Checkbox changes
    document.getElementById('research-cards-grid')?.addEventListener('change', (e) => {
      if (e.target.classList.contains('card-checkbox')) {
        const cardId = e.target.getAttribute('data-card-id');
        state.cardStates[cardId].selected = e.target.checked;
        const cardEl = document.getElementById(`card-card-${cardId}`);
        if (cardEl) {
          cardEl.classList.toggle('selected', e.target.checked);
        }
        updateExecutiveKPIs();
      }
    });

    // Card Details Modal & Add to Plan
    document.getElementById('research-cards-grid')?.addEventListener('click', (e) => {
      const detailBtn = e.target.closest('.btn-card-details');
      if (detailBtn) {
        const cardId = detailBtn.getAttribute('data-card-id');
        openCardModal(cardId);
        return;
      }

      const addBtn = e.target.closest('.btn-add-plan');
      if (addBtn) {
        const cardId = addBtn.getAttribute('data-card-id');
        addToTargetPlan('research', cardId);
      }
    });

    // Batch Actions: Select All / Clear All
    document.getElementById('btn-select-all')?.addEventListener('click', () => {
      getFilteredCards().forEach((c) => {
        state.cardStates[c.id].selected = true;
      });
      renderResearchCards();
      updateExecutiveKPIs();
    });

    document.getElementById('btn-clear-all')?.addEventListener('click', () => {
      getFilteredCards().forEach((c) => {
        state.cardStates[c.id].selected = false;
      });
      renderResearchCards();
      updateExecutiveKPIs();
    });

    // Buildings Add Goal
    document.getElementById('buildings-grid')?.addEventListener('click', (e) => {
      const bldAdd = e.target.closest('[data-bld-add]');
      if (bldAdd) {
        const bId = bldAdd.getAttribute('data-bld-add');
        addToTargetPlan('building', bId);
      }
    });

    // Pets Add Goal
    document.getElementById('pets-grid')?.addEventListener('click', (e) => {
      const petAdd = e.target.closest('[data-pet-add]');
      if (petAdd) {
        const pName = petAdd.getAttribute('data-pet-add');
        addToTargetPlan('pet', pName);
      }
    });

    // Target Plan Cart Drawer Open/Close
    document.getElementById('btn-open-cart')?.addEventListener('click', toggleCartDrawer);
    document.getElementById('btn-close-cart')?.addEventListener('click', toggleCartDrawer);
    document.getElementById('cart-drawer-overlay')?.addEventListener('click', toggleCartDrawer);

    // Export Plan CSV
    document.getElementById('btn-export-plan-csv')?.addEventListener('click', exportPlanToCSV);
    document.getElementById('btn-clear-plan')?.addEventListener('click', () => {
      state.targetPlan = [];
      updateCartDrawer();
    });

    // Modal Close
    document.getElementById('btn-close-modal')?.addEventListener('click', closeModal);
    document.getElementById('modal-overlay')?.addEventListener('click', (e) => {
      if (e.target.id === 'modal-overlay') closeModal();
    });
  }

  // Shopping Cart / Target Plan Manager
  function addToTargetPlan(type, itemId) {
    let itemObj = null;

    if (type === 'research') {
      const card = window.GAME_DATA.cards.find((c) => c.id === itemId);
      const cState = state.cardStates[itemId];
      const delta = calculateCardDeltaCosts(card, cState.currentLevel, cState.targetLevel);
      itemObj = {
        id: `plan_${Date.now()}_${Math.random().toString(36).substr(2, 4)}`,
        type: 'Research Card',
        title: card.name,
        subtitle: `${card.tree} (${card.tier}) • Lv ${cState.currentLevel} → Lv ${cState.targetLevel}`,
        costs: delta
      };
    } else if (type === 'building') {
      const bld = window.GAME_DATA.buildings.find((b) => b.id === itemId);
      const bState = state.buildingStates[itemId];
      itemObj = {
        id: `plan_${Date.now()}_${Math.random().toString(36).substr(2, 4)}`,
        type: 'Building Upgrade',
        title: bld.name,
        subtitle: `Target Level: ${bState.targetLevel}`,
        costs: bld.total_costs
      };
    } else if (type === 'pet') {
      const pet = window.GAME_DATA.pets.find((p) => p.name === itemId);
      itemObj = {
        id: `plan_${Date.now()}_${Math.random().toString(36).substr(2, 4)}`,
        type: 'Pet Taming',
        title: pet.name,
        subtitle: `Levels 1 → ${pet.max_level}`,
        costs: {
          'Pet Food': pet.total_food,
          'Advancement Stones': pet.total_stones
        }
      };
    }

    if (itemObj) {
      state.targetPlan.push(itemObj);
      updateCartDrawer();
      showToast(`Added "${itemObj.title}" to your Target Plan!`);
    }
  }

  function toggleCartDrawer() {
    const drawer = document.getElementById('cart-drawer');
    const overlay = document.getElementById('cart-drawer-overlay');
    if (drawer && overlay) {
      const isOpen = drawer.classList.contains('open');
      drawer.classList.toggle('open', !isOpen);
      overlay.classList.toggle('open', !isOpen);
    }
  }

  function updateCartDrawer() {
    const countBadge = document.getElementById('cart-count-badge');
    if (countBadge) countBadge.innerText = state.targetPlan.length;

    const listContainer = document.getElementById('cart-items-list');
    if (!listContainer) return;

    if (state.targetPlan.length === 0) {
      listContainer.innerHTML = `
        <div style="text-align: center; color: var(--text-muted); padding: 3rem 1rem;">
          <p style="font-size: 2rem; margin-bottom: 0.5rem;">🛒</p>
          <h4>Your Target Plan is Empty</h4>
          <p style="font-size: 0.8rem; margin-top: 0.25rem;">Click "+ Add to Plan" on any Card, Building, or Pet to build your upgrade roadmap.</p>
        </div>
      `;
      document.getElementById('cart-grand-totals').innerHTML = '';
      return;
    }

    listContainer.innerHTML = state.targetPlan
      .map(
        (item) => `
        <div class="cart-item">
          <div class="cart-item-info">
            <div class="cart-item-title">${item.title}</div>
            <div class="cart-item-sub">${item.subtitle}</div>
          </div>
          <button class="btn-remove-cart" data-remove-id="${item.id}" title="Remove">✕</button>
        </div>
      `
      )
      .join('');

    // Attach remove listeners
    listContainer.querySelectorAll('.btn-remove-cart').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.getAttribute('data-remove-id');
        state.targetPlan = state.targetPlan.filter((it) => it.id !== id);
        updateCartDrawer();
      });
    });

    // Grand Totals in Cart
    const grand = {};
    state.targetPlan.forEach((it) => {
      for (const [r, val] of Object.entries(it.costs)) {
        grand[r] = (grand[r] || 0) + val;
      }
    });

    const totalsContainer = document.getElementById('cart-grand-totals');
    if (totalsContainer) {
      totalsContainer.innerHTML = Object.entries(grand)
        .map(
          ([r, v]) => `
          <div class="cart-total-pill">
            <span style="color:var(--text-muted);">${r}:</span>
            <strong style="color:var(--color-primary);">${formatNum(v)}</strong>
          </div>
        `
        )
        .join('');
    }
  }

  // Export Plan to Formatted CSV
  function exportPlanToCSV() {
    if (state.targetPlan.length === 0) {
      alert('Target plan is empty! Add cards or buildings first.');
      return;
    }

    let csv = 'Type,Goal Name,Scope,Resource,Requirement\n';
    state.targetPlan.forEach((it) => {
      for (const [r, val] of Object.entries(it.costs)) {
        csv += `"${it.type}","${it.title}","${it.subtitle}","${r}",${val}\n`;
      }
    });

    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.setAttribute('href', url);
    link.setAttribute('download', `Whiteout_Survival_Target_Plan_${new Date().toISOString().slice(0, 10)}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  }

  // Card Breakdown Modal
  function openCardModal(cardId) {
    const card = window.GAME_DATA.cards.find((c) => c.id === cardId);
    if (!card) return;

    document.getElementById('modal-card-title').innerText = `${card.name} (${card.tree} - ${card.tier})`;
    const tableBody = document.getElementById('modal-card-table-body');
    const tableHead = document.getElementById('modal-card-table-head');

    if (tableHead) {
      tableHead.innerHTML = `
        <tr>
          <th>Level</th>
          ${card.resources.map((r) => `<th>${r}</th>`).join('')}
        </tr>
      `;
    }

    if (tableBody) {
      tableBody.innerHTML = card.levels
        .map(
          (lvl) => `
        <tr>
          <td><strong>Level ${lvl.level}</strong></td>
          ${card.resources.map((r) => `<td>${formatNum(lvl.costs[r] || 0)}</td>`).join('')}
        </tr>
      `
        )
        .join('');
    }

    const overlay = document.getElementById('modal-overlay');
    if (overlay) overlay.classList.add('open');
  }

  function closeModal() {
    const overlay = document.getElementById('modal-overlay');
    if (overlay) overlay.classList.remove('open');
  }

  // Toast Notification
  function showToast(msg) {
    let toast = document.getElementById('app-toast');
    if (!toast) {
      toast = document.createElement('div');
      toast.id = 'app-toast';
      toast.style.cssText = `
        position: fixed;
        bottom: 2rem;
        left: 50%;
        transform: translateX(-50%);
        background: rgba(15, 23, 42, 0.95);
        border: 1px solid var(--color-primary);
        color: #fff;
        padding: 0.75rem 1.5rem;
        border-radius: 9999px;
        font-size: 0.88rem;
        font-weight: 600;
        z-index: 2000;
        box-shadow: 0 10px 25px rgba(0,0,0,0.5);
        transition: opacity 0.3s ease;
      `;
      document.body.appendChild(toast);
    }
    toast.innerText = msg;
    toast.style.opacity = '1';
    setTimeout(() => {
      toast.style.opacity = '0';
    }, 2400);
  }

  // Auto-init on DOM ready
  document.addEventListener('DOMContentLoaded', init);
})();
