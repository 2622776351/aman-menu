import { CATEGORIES, exportRecipesToExcel, parseExcelFile } from './excel-client.js';

const API_BASE = 'https://kjgyiyuxzejljnkydbjs.supabase.co/functions/v1/aman-api';
const CATEGORY_MAP = new Map(CATEGORIES.map((c) => [c.name, c]));
const TOKEN_STORAGE_KEY = 'aman_recipe_edit_token_v2';

const state = {
  recipes: [],
  storageMode: 'supabase',
  isEditor: false,
  token: localStorage.getItem(TOKEN_STORAGE_KEY) || '',
  search: '',
  prefFilter: 'all',
  categoryFilter: 'all',
  selectedModalCategory: '其他美食',
  selectedImportFile: null,
  isSpinning: false
};

const el = {
  storageBadge: document.getElementById('storageBadge'),
  modeBadge: document.getElementById('modeBadge'),
  btnAuthToggle: document.getElementById('btnAuthToggle'),
  btnExport: document.getElementById('btnExport'),
  btnJumpPicker: document.getElementById('btnJumpPicker'),
  editorToolbar: document.getElementById('editorToolbar'),
  btnAddOpen: document.getElementById('btnAddOpen'),
  btnImportOpen: document.getElementById('btnImportOpen'),

  kpiTotal: document.getElementById('kpiTotal'),
  kpiLike: document.getElementById('kpiLike'),
  kpiDislike: document.getElementById('kpiDislike'),
  kpiNote: document.getElementById('kpiNote'),
  kpiRate: document.getElementById('kpiRate'),

  filteredCount: document.getElementById('filteredCount'),
  searchInput: document.getElementById('searchInput'),
  tabCountAll: document.getElementById('tabCountAll'),
  tabCountLike: document.getElementById('tabCountLike'),
  tabCountDislike: document.getElementById('tabCountDislike'),
  categoryStrip: document.getElementById('categoryStrip'),
  recipeList: document.getElementById('recipeList'),

  pickerSection: document.getElementById('pickerSection'),
  pickerCategory: document.getElementById('pickerCategory'),
  pickerStage: document.getElementById('pickerStage'),
  pickerResultName: document.getElementById('pickerResultName'),
  pickerResultMeta: document.getElementById('pickerResultMeta'),
  btnSpinPicker: document.getElementById('btnSpinPicker'),

  portraitFav: document.getElementById('portraitFav'),
  portraitAvoid: document.getElementById('portraitAvoid'),
  portraitMost: document.getElementById('portraitMost'),
  portraitNoteRate: document.getElementById('portraitNoteRate'),
  dashboardRows: document.getElementById('dashboardRows'),

  authModal: document.getElementById('authModal'),
  authForm: document.getElementById('authForm'),
  passwordInput: document.getElementById('passwordInput'),
  authError: document.getElementById('authError'),
  btnAuthSubmit: document.getElementById('btnAuthSubmit'),

  recipeModal: document.getElementById('recipeModal'),
  recipeModalTitle: document.getElementById('recipeModalTitle'),
  recipeForm: document.getElementById('recipeForm'),
  recipeId: document.getElementById('recipeId'),
  recipeName: document.getElementById('recipeName'),
  recipeNote: document.getElementById('recipeNote'),
  modalCategoryPicker: document.getElementById('modalCategoryPicker'),
  recipeError: document.getElementById('recipeError'),
  btnRecipeSubmit: document.getElementById('btnRecipeSubmit'),

  importModal: document.getElementById('importModal'),
  importForm: document.getElementById('importForm'),
  importDropzone: document.getElementById('importDropzone'),
  excelFileInput: document.getElementById('excelFileInput'),
  dropzoneText: document.getElementById('dropzoneText'),
  importError: document.getElementById('importError'),
  btnImportSubmit: document.getElementById('btnImportSubmit'),

  toastStack: document.getElementById('toastStack')
};

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function showToast(message, type = 'success') {
  const toast = document.createElement('div');
  toast.className = `toast ${type}`;
  toast.textContent = message;
  el.toastStack.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transform = 'translateY(8px)';
    toast.style.transition = 'opacity 0.2s ease, transform 0.2s ease';
    setTimeout(() => toast.remove(), 220);
  }, 2600);
}

function authHeaders() {
  const headers = { 'Content-Type': 'application/json' };
  if (state.token) {
    headers['x-edit-token'] = state.token;
  }
  return headers;
}

async function apiFetch(path, options = {}) {
  const res = await fetch(`${API_BASE}${path}`, options);
  const contentType = res.headers.get('content-type') || '';
  const data = contentType.includes('application/json') ? await res.json() : null;
  if (!res.ok) {
    if (res.status === 401 && state.isEditor) {
      setEditorState(false, '');
    }
    throw new Error(data?.error || `请求失败 (${res.status})`);
  }
  return data;
}

function openModal(modalEl) {
  modalEl.hidden = false;
  document.body.style.overflow = 'hidden';
}

function closeModal(modalEl) {
  modalEl.hidden = true;
  document.body.style.overflow = '';
}

function setEditorState(isEditor, token) {
  state.isEditor = Boolean(isEditor);
  state.token = token || '';
  if (state.isEditor && state.token) {
    localStorage.setItem(TOKEN_STORAGE_KEY, state.token);
  } else {
    localStorage.removeItem(TOKEN_STORAGE_KEY);
  }
  renderAuthUI();
  renderRecipeList();
}

function computeStats() {
  const total = state.recipes.length;
  let likeCount = 0;
  let dislikeCount = 0;
  let noteCount = 0;

  const byCategory = new Map(
    CATEGORIES.map((c) => [c.name, { ...c, like: 0, dislike: 0, total: 0, rate: 0 }])
  );

  for (const item of state.recipes) {
    const isLike = item.preference !== 'dislike';
    if (isLike) likeCount += 1;
    else dislikeCount += 1;

    if (item.note && item.note.trim().length > 0) {
      noteCount += 1;
    }

    const catEntry = byCategory.get(item.category) || byCategory.get('其他美食');
    if (isLike) catEntry.like += 1;
    else catEntry.dislike += 1;
    catEntry.total += 1;
  }

  const catList = Array.from(byCategory.values()).map((c) => ({
    ...c,
    rate: c.total === 0 ? 0 : Math.round((c.like / c.total) * 100)
  }));

  const pickMax = (key) => {
    let best = null;
    for (const c of catList) {
      if (c[key] > 0 && (!best || c[key] > best[key])) {
        best = c;
      }
    }
    return best ? best.name : '—';
  };

  return {
    total,
    likeCount,
    dislikeCount,
    noteCount,
    likeRate: total === 0 ? 0 : Math.round((likeCount / total) * 100),
    noteRate: total === 0 ? 0 : Math.round((noteCount / total) * 100),
    favCategory: pickMax('like'),
    avoidCategory: pickMax('dislike'),
    mostCategory: pickMax('total'),
    catList
  };
}

function getFilteredRecipes() {
  const q = state.search.trim().toLowerCase();
  return state.recipes.filter((item) => {
    if (state.prefFilter !== 'all' && item.preference !== state.prefFilter) {
      return false;
    }
    if (state.categoryFilter !== 'all' && item.category !== state.categoryFilter) {
      return false;
    }
    if (q) {
      const hay = `${item.name} ${item.category} ${item.note || ''}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function renderAuthUI() {
  el.storageBadge.textContent = '☁ 云端实时同步';

  if (state.isEditor) {
    el.modeBadge.textContent = '🔓 已解锁编辑模式';
    el.modeBadge.classList.remove('locked');
    el.modeBadge.classList.add('unlocked');
    el.btnAuthToggle.innerHTML = '<span class="btn-ico">🔒</span>锁定编辑';
    el.btnAuthToggle.classList.add('is-unlocked');
    el.editorToolbar.hidden = false;
  } else {
    el.modeBadge.textContent = '👀 只读浏览模式';
    el.modeBadge.classList.add('locked');
    el.modeBadge.classList.remove('unlocked');
    el.btnAuthToggle.innerHTML = '<span class="btn-ico">🔐</span>解锁编辑';
    el.btnAuthToggle.classList.remove('is-unlocked');
    el.editorToolbar.hidden = true;
  }
}

function renderAll() {
  const stats = computeStats();

  el.kpiTotal.textContent = stats.total;
  el.kpiLike.textContent = stats.likeCount;
  el.kpiDislike.textContent = stats.dislikeCount;
  el.kpiNote.textContent = stats.noteCount;
  el.kpiRate.textContent = `${stats.likeRate}%`;

  el.tabCountAll.textContent = stats.total;
  el.tabCountLike.textContent = stats.likeCount;
  el.tabCountDislike.textContent = stats.dislikeCount;

  el.portraitFav.textContent = stats.favCategory;
  el.portraitAvoid.textContent = stats.avoidCategory;
  el.portraitMost.textContent = stats.mostCategory;
  el.portraitNoteRate.textContent = `${stats.noteRate}%`;

  renderCategoryStrip(stats);
  renderDashboard(stats);
  renderPickerOptions(stats);
  renderRecipeList();
}

function renderCategoryStrip(stats) {
  const chips = [
    `<button type="button" class="cat-chip ${state.categoryFilter === 'all' ? 'active' : ''}" data-cat="all" style="background:#FFE6F0;color:#B52360;">全部分类 <span class="chip-count">${stats.total}</span></button>`
  ];

  for (const c of stats.catList) {
    const active = state.categoryFilter === c.name ? 'active' : '';
    chips.push(
      `<button type="button" class="cat-chip ${active}" data-cat="${escapeHtml(c.name)}" style="background:${c.bg};color:${c.text};">${escapeHtml(c.name)} <span class="chip-count">${c.total}</span></button>`
    );
  }
  el.categoryStrip.innerHTML = chips.join('');
}

function renderDashboard(stats) {
  el.dashboardRows.innerHTML = stats.catList
    .map((c) => {
      const likePct = c.total === 0 ? 0 : (c.like / c.total) * 100;
      const dislikePct = c.total === 0 ? 0 : (c.dislike / c.total) * 100;
      const isActive = state.categoryFilter === c.name ? 'active' : '';
      return `
        <button type="button" class="dash-row ${isActive}" data-dash-cat="${escapeHtml(c.name)}">
          <div class="dash-row-top">
            <span class="dash-cat-tag" style="background:${c.bg};color:${c.text};">${escapeHtml(c.name)}</span>
            <span class="dash-num ${c.like > 0 ? 'like' : 'muted'}">${c.like}</span>
            <span class="dash-num ${c.dislike > 0 ? 'dislike' : 'muted'}">${c.dislike}</span>
            <span class="dash-rate">${c.rate}%</span>
          </div>
          <div class="dash-bar-track">
            <div class="dash-bar-like" style="width:${likePct}%"></div>
            <div class="dash-bar-dislike" style="width:${dislikePct}%"></div>
          </div>
        </button>
      `;
    })
    .join('');
}

function renderPickerOptions(stats) {
  const prev = el.pickerCategory.value || 'all';
  const options = ['<option value="all">全部爱吃</option>'];
  for (const c of stats.catList) {
    if (c.like > 0) {
      options.push(
        `<option value="${escapeHtml(c.name)}">${escapeHtml(c.name)} (${c.like})</option>`
      );
    }
  }
  el.pickerCategory.innerHTML = options.join('');
  if (Array.from(el.pickerCategory.options).some((opt) => opt.value === prev)) {
    el.pickerCategory.value = prev;
  }
}

function renderRecipeList() {
  const filtered = getFilteredRecipes();
  el.filteredCount.textContent = `显示 ${filtered.length} / ${state.recipes.length} 项`;

  if (filtered.length === 0) {
    const isFiltering = state.search || state.prefFilter !== 'all' || state.categoryFilter !== 'all';
    el.recipeList.innerHTML = `
      <div class="empty-state">
        <div class="empty-emoji">${isFiltering ? '🔍' : '🍽️'}</div>
        <p>${isFiltering ? '没有找到符合条件的菜品，换个关键词或分类试试吧～' : '食谱还是空的，解锁编辑后就能添加第一道菜啦！'}</p>
        ${
          isFiltering
            ? '<button type="button" class="btn btn-outline btn-sm" id="btnResetFilters">清除全部筛选</button>'
            : state.isEditor
              ? '<button type="button" class="btn btn-primary btn-sm" id="btnEmptyAdd">＋ 新增第一道菜</button>'
              : ''
        }
      </div>
    `;
    return;
  }

  el.recipeList.innerHTML = filtered
    .map((item, idx) => {
      const isLike = item.preference !== 'dislike';
      const cat = CATEGORY_MAP.get(item.category) || CATEGORY_MAP.get('其他美食');
      const prefLabel = isLike ? '♥ 爱吃' : '✕ 不吃';
      const prefClass = isLike ? 'like' : 'dislike';

      const prefBadgeHtml = state.isEditor
        ? `<button type="button" class="pref-badge ${prefClass} clickable" data-toggle-id="${item.id}" title="点击快速切换爱吃/不吃">${prefLabel}</button>`
        : `<span class="pref-badge ${prefClass}">${prefLabel}</span>`;

      const actionsHtml = state.isEditor
        ? `
          <div class="recipe-actions">
            <button type="button" class="row-btn" data-edit-id="${item.id}">编辑</button>
            <button type="button" class="row-btn danger" data-delete-id="${item.id}">删除</button>
          </div>
        `
        : '';

      const noteHtml = item.note
        ? `<div class="recipe-note">✎ ${escapeHtml(item.note)}</div>`
        : `<div class="recipe-note empty">暂无备注</div>`;

      return `
        <article class="recipe-row ${isLike ? 'is-like' : 'is-dislike'}">
          <div class="recipe-index">${idx + 1}</div>
          <div class="recipe-body">
            <div class="recipe-top-line">
              <span class="recipe-name">${escapeHtml(item.name)}</span>
              <span class="cat-badge" style="background:${cat.bg};color:${cat.text};">${escapeHtml(cat.name)}</span>
              ${prefBadgeHtml}
            </div>
            ${noteHtml}
          </div>
          ${actionsHtml}
        </article>
      `;
    })
    .join('');
}

function renderModalCategories() {
  el.modalCategoryPicker.innerHTML = CATEGORIES.map((c) => {
    const selected = state.selectedModalCategory === c.name ? 'selected' : '';
    return `<button type="button" class="cat-option ${selected}" data-modal-cat="${escapeHtml(c.name)}" style="background:${c.bg};color:${c.text};">${escapeHtml(c.name)}</button>`;
  }).join('');
}

async function loadInitialData() {
  try {
    const [recipeData, authData] = await Promise.all([
      apiFetch('/recipes'),
      apiFetch('/auth', { headers: authHeaders() })
    ]);
    state.recipes = recipeData.recipes || [];
    state.storageMode = recipeData.storageMode || authData.storageMode || 'supabase';
    setEditorState(authData.authenticated, authData.authenticated ? state.token : '');
    renderAll();
  } catch (err) {
    el.recipeList.innerHTML = `<div class="empty-state"><div class="empty-emoji">⚠️</div><p>云端加载失败：${escapeHtml(err.message)}</p></div>`;
    showToast(err.message, 'error');
  }
}

function openAddModal() {
  el.recipeModalTitle.textContent = '✿ 新增菜品';
  el.recipeId.value = '';
  el.recipeName.value = '';
  el.recipeNote.value = '';
  el.recipeForm.querySelector('input[name="preference"][value="like"]').checked = true;
  state.selectedModalCategory =
    state.categoryFilter !== 'all' ? state.categoryFilter : '主食米面';
  renderModalCategories();
  el.recipeError.hidden = true;
  openModal(el.recipeModal);
  setTimeout(() => el.recipeName.focus(), 60);
}

function openEditModal(id) {
  const item = state.recipes.find((r) => Number(r.id) === Number(id));
  if (!item) return;
  el.recipeModalTitle.textContent = '✎ 编辑菜品';
  el.recipeId.value = String(item.id);
  el.recipeName.value = item.name;
  el.recipeNote.value = item.note || '';
  const prefVal = item.preference === 'dislike' ? 'dislike' : 'like';
  el.recipeForm.querySelector(`input[name="preference"][value="${prefVal}"]`).checked = true;
  state.selectedModalCategory = CATEGORY_MAP.has(item.category) ? item.category : '其他美食';
  renderModalCategories();
  el.recipeError.hidden = true;
  openModal(el.recipeModal);
  setTimeout(() => el.recipeName.focus(), 60);
}

async function handleTogglePreference(id) {
  const item = state.recipes.find((r) => Number(r.id) === Number(id));
  if (!item) return;
  const nextPref = item.preference === 'dislike' ? 'like' : 'dislike';
  try {
    const res = await apiFetch('/recipes', {
      method: 'PATCH',
      headers: authHeaders(),
      body: JSON.stringify({
        id: item.id,
        name: item.name,
        category: item.category,
        preference: nextPref,
        note: item.note
      })
    });
    const idx = state.recipes.findIndex((r) => Number(r.id) === Number(item.id));
    if (idx !== -1) state.recipes[idx] = res.recipe;
    renderAll();
    showToast(`已将「${item.name}」切换为 ${nextPref === 'like' ? '♥ 爱吃' : '✕ 不吃'}`);
  } catch (err) {
    showToast(err.message, 'error');
  }
}

async function handleDeleteRecipe(id) {
  const item = state.recipes.find((r) => Number(r.id) === Number(id));
  if (!item) return;
  const ok = window.confirm(`确定要删除「${item.name}」吗？删除后无法恢复。`);
  if (!ok) return;

  try {
    await apiFetch(`/recipes?id=${encodeURIComponent(item.id)}`, {
      method: 'DELETE',
      headers: authHeaders()
    });
    state.recipes = state.recipes.filter((r) => Number(r.id) !== Number(item.id));
    renderAll();
    showToast(`已删除「${item.name}」`);
  } catch (err) {
    showToast(err.message, 'error');
  }
}

function handleSpinPicker() {
  if (state.isSpinning) return;
  const chosenCat = el.pickerCategory.value;
  const pool = state.recipes.filter(
    (r) => r.preference === 'like' && (chosenCat === 'all' || r.category === chosenCat)
  );

  if (pool.length === 0) {
    el.pickerResultName.textContent = '还没有「♥ 爱吃」菜品呢';
    el.pickerResultMeta.textContent = state.isEditor
      ? '点击上方「＋ 新增菜品」加几个爱吃的就能抽签啦～'
      : '解锁编辑并添加几道爱吃的菜品后即可抽签～';
    return;
  }

  state.isSpinning = true;
  el.btnSpinPicker.disabled = true;
  el.pickerStage.classList.remove('pop');
  el.pickerStage.classList.add('spinning');

  let ticks = 0;
  const totalTicks = pool.length === 1 ? 6 : 16;
  const timer = setInterval(() => {
    const sample = pool[Math.floor(Math.random() * pool.length)];
    el.pickerResultName.textContent = sample.name;
    el.pickerResultMeta.textContent = `${sample.category} · 正在抽选中...`;
    ticks += 1;

    if (ticks >= totalTicks) {
      clearInterval(timer);
      const winner = pool[Math.floor(Math.random() * pool.length)];
      el.pickerStage.classList.remove('spinning');
      el.pickerStage.classList.add('pop');
      el.pickerResultName.textContent = `🎉 ${winner.name}`;
      el.pickerResultMeta.textContent = winner.note
        ? `${winner.category} · ${winner.note}`
        : `${winner.category} · 今天就吃它啦！`;
      state.isSpinning = false;
      el.btnSpinPicker.disabled = false;
    }
  }, 65);
}

// ---------- Event Bindings ----------
el.btnAuthToggle.addEventListener('click', () => {
  if (state.isEditor) {
    setEditorState(false, '');
    showToast('已锁定编辑模式，当前为只读浏览');
    return;
  }
  el.passwordInput.value = '';
  el.authError.hidden = true;
  openModal(el.authModal);
  setTimeout(() => el.passwordInput.focus(), 60);
});

el.authForm.addEventListener('submit', async (e) => {
  e.preventDefault();
  el.authError.hidden = true;
  el.btnAuthSubmit.disabled = true;
  try {
    const res = await apiFetch('/auth', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ password: el.passwordInput.value })
    });
    setEditorState(true, res.token);
    closeModal(el.authModal);
    showToast('解锁成功！现在可以新增、修改或导入食谱了');
  } catch (err) {
    el.authError.textContent = err.message;
    el.authError.hidden = false;
  } finally {
    el.btnAuthSubmit.disabled = false;
  }
});

el.btnExport.addEventListener('click', async () => {
  el.btnExport.disabled = true;
  try {
    await exportRecipesToExcel(state.recipes);
    showToast('已导出《阿满的食谱.xlsx》');
  } catch (err) {
    showToast(err.message || '导出失败', 'error');
  } finally {
    el.btnExport.disabled = false;
  }
});

el.btnJumpPicker.addEventListener('click', () => {
  el.pickerSection.scrollIntoView({ behavior: 'smooth', block: 'center' });
  handleSpinPicker();
});

el.btnSpinPicker.addEventListener('click', handleSpinPicker);
el.btnAddOpen.addEventListener('click', openAddModal);

el.btnImportOpen.addEventListener('click', () => {
  state.selectedImportFile = null;
  el.excelFileInput.value = '';
  el.dropzoneText.textContent = '点击选择或拖入 .xlsx 文件';
  el.importError.hidden = true;
  openModal(el.importModal);
});

el.searchInput.addEventListener('input', (e) => {
  state.search = e.target.value;
  renderRecipeList();
});

document.querySelectorAll('.pref-tab').forEach((btn) => {
  btn.addEventListener('click', () => {
    state.prefFilter = btn.dataset.pref;
    document.querySelectorAll('.pref-tab').forEach((b) => b.classList.remove('active'));
    btn.classList.add('active');
    renderRecipeList();
  });
});

el.categoryStrip.addEventListener('click', (e) => {
  const chip = e.target.closest('[data-cat]');
  if (!chip) return;
  state.categoryFilter = chip.dataset.cat;
  renderAll();
});

el.dashboardRows.addEventListener('click', (e) => {
  const row = e.target.closest('[data-dash-cat]');
  if (!row) return;
  const cat = row.dataset.dashCat;
  state.categoryFilter = state.categoryFilter === cat ? 'all' : cat;
  renderAll();
});

el.recipeList.addEventListener('click', (e) => {
  const editBtn = e.target.closest('[data-edit-id]');
  if (editBtn) {
    openEditModal(editBtn.dataset.editId);
    return;
  }
  const delBtn = e.target.closest('[data-delete-id]');
  if (delBtn) {
    handleDeleteRecipe(delBtn.dataset.deleteId);
    return;
  }
  const toggleBtn = e.target.closest('[data-toggle-id]');
  if (toggleBtn) {
    handleTogglePreference(toggleBtn.dataset.toggleId);
    return;
  }
  if (e.target.closest('#btnResetFilters')) {
    state.search = '';
    state.prefFilter = 'all';
    state.categoryFilter = 'all';
    el.searchInput.value = '';
    document.querySelectorAll('.pref-tab').forEach((b) => {
      b.classList.toggle('active', b.dataset.pref === 'all');
    });
    renderAll();
    return;
  }
  if (e.target.closest('#btnEmptyAdd')) {
    openAddModal();
  }
});

el.modalCategoryPicker.addEventListener('click', (e) => {
  const btn = e.target.closest('[data-modal-cat]');
  if (!btn) return;
  state.selectedModalCategory = btn.dataset.modalCat;
  renderModalCategories();
});

el.recipeForm.addEventListener('submit', async (e) => {
  e.preventDefault();
  el.recipeError.hidden = true;
  el.btnRecipeSubmit.disabled = true;

  const id = el.recipeId.value;
  const payload = {
    name: el.recipeName.value.trim(),
    category: state.selectedModalCategory,
    preference: el.recipeForm.querySelector('input[name="preference"]:checked')?.value || 'like',
    note: el.recipeNote.value.trim()
  };

  try {
    if (id) {
      const res = await apiFetch('/recipes', {
        method: 'PATCH',
        headers: authHeaders(),
        body: JSON.stringify({ id: Number(id), ...payload })
      });
      const idx = state.recipes.findIndex((r) => Number(r.id) === Number(id));
      if (idx !== -1) state.recipes[idx] = res.recipe;
      showToast(`已更新「${res.recipe.name}」`);
    } else {
      const res = await apiFetch('/recipes', {
        method: 'POST',
        headers: authHeaders(),
        body: JSON.stringify(payload)
      });
      state.recipes.push(res.recipe);
      showToast(`已添加「${res.recipe.name}」`);
    }
    closeModal(el.recipeModal);
    renderAll();
  } catch (err) {
    el.recipeError.textContent = err.message;
    el.recipeError.hidden = false;
  } finally {
    el.btnRecipeSubmit.disabled = false;
  }
});

function selectImportFile(file) {
  if (!file) return;
  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    el.importError.textContent = '请选择 .xlsx 格式的 Excel 文件';
    el.importError.hidden = false;
    return;
  }
  state.selectedImportFile = file;
  el.dropzoneText.textContent = `已选择：${file.name}`;
  el.importError.hidden = true;
}

el.excelFileInput.addEventListener('change', (e) => {
  selectImportFile(e.target.files?.[0]);
});

el.importDropzone.addEventListener('dragover', (e) => {
  e.preventDefault();
  el.importDropzone.classList.add('dragover');
});

el.importDropzone.addEventListener('dragleave', () => {
  el.importDropzone.classList.remove('dragover');
});

el.importDropzone.addEventListener('drop', (e) => {
  e.preventDefault();
  el.importDropzone.classList.remove('dragover');
  selectImportFile(e.dataTransfer?.files?.[0]);
});

el.importForm.addEventListener('submit', async (e) => {
  e.preventDefault();
  el.importError.hidden = true;
  if (!state.selectedImportFile) {
    el.importError.textContent = '请先选择一个 .xlsx 文件';
    el.importError.hidden = false;
    return;
  }

  el.btnImportSubmit.disabled = true;
  try {
    const items = await parseExcelFile(state.selectedImportFile);
    const mode = el.importForm.querySelector('input[name="importMode"]:checked')?.value || 'merge';
    const res = await apiFetch('/import', {
      method: 'POST',
      headers: authHeaders(),
      body: JSON.stringify({ items, mode })
    });
    state.recipes = res.recipes || [];
    closeModal(el.importModal);
    renderAll();
    const s = res.summary || {};
    showToast(`导入成功！新增 ${s.inserted ?? 0} 项，更新 ${s.updated ?? 0} 项`);
  } catch (err) {
    el.importError.textContent = err.message;
    el.importError.hidden = false;
  } finally {
    el.btnImportSubmit.disabled = false;
  }
});

document.querySelectorAll('[data-close-modal]').forEach((btn) => {
  btn.addEventListener('click', () => {
    const target = document.getElementById(btn.dataset.closeModal);
    if (target) closeModal(target);
  });
});

[el.authModal, el.recipeModal, el.importModal].forEach((modal) => {
  modal.addEventListener('click', (e) => {
    if (e.target === modal) closeModal(modal);
  });
});

window.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') {
    [el.authModal, el.recipeModal, el.importModal].forEach((m) => {
      if (!m.hidden) closeModal(m);
    });
  }
});

loadInitialData();
