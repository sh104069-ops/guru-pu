'use strict';
/* =========================================================
   授業グループ編成アプリ
   - データはブラウザ(localStorage)に自動保存
   - 保存ファイル(JSON)の出力・読込
   - Excel(.xlsx)の出力・読込（SheetJS使用）
   ========================================================= */
(() => {
  const STORAGE_KEY = 'jugyou-group-app-v1';
  const OVERVIEW = '__overview__';

  const COLORS = [
    { key: 'yellow', label: '黄' },
    { key: 'pink',   label: '桃' },
    { key: 'blue',   label: '青' },
    { key: 'green',  label: '緑' },
    { key: 'orange', label: '橙' },
    { key: 'purple', label: '紫' }
  ];

  // [教科名, 1対1パターンを使うか]
  const DEFAULT_SUBJECTS = [
    ['国語', true], ['数学', true], ['理科', false], ['社会', false], ['外国語', false],
    ['保健体育', false], ['音楽', false], ['美術', false], ['生活単元学習', false]
  ];

  /* ---------- ユーティリティ ---------- */
  const $ = (s, r = document) => r.querySelector(s);
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const uid = () => Math.random().toString(36).slice(2, 9) + Date.now().toString(36).slice(-5);
  const circled = (n) => (n >= 1 && n <= 20 ? String.fromCharCode(0x245f + n) : `(${n})`);
  const today = () => {
    const d = new Date();
    return `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
  };
  const colorOk = (c) => COLORS.some((x) => x.key === c);

  let toastTimer = null;
  function toast(msg) {
    const t = $('#toast');
    t.textContent = msg;
    t.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => t.classList.remove('show'), 2600);
  }

  /* ---------- データ ---------- */
  function makeGroup(type, name) {
    return { id: uid(), type, name, teachers: 1, teacherNames: '', studentIds: [] };
  }
  function makeSubject(name, allowIndividual) {
    return {
      id: uid(), name, allowIndividual: !!allowIndividual,
      groups: [makeGroup('group', 'グループ①'), makeGroup('group', 'グループ②')]
    };
  }
  function createDefault() {
    return {
      version: 1,
      title: '授業グループ編成',
      students: [],
      subjects: DEFAULT_SUBJECTS.map(([n, ind]) => makeSubject(n, ind)),
      activeTab: null
    };
  }

  function normalize(s) {
    if (!s || !Array.isArray(s.students) || !Array.isArray(s.subjects)) return null;
    const students = s.students
      .filter((st) => st && st.id != null && typeof st.name === 'string')
      .map((st) => ({ id: String(st.id), name: st.name, color: colorOk(st.color) ? st.color : 'yellow' }));
    const ids = new Set(students.map((st) => st.id));
    const subjects = s.subjects.filter((x) => x && x.name).map((sub) => {
      const seen = new Set();
      const groups = (Array.isArray(sub.groups) ? sub.groups : []).map((g) => ({
        id: String(g.id || uid()),
        type: g.type === 'individual' ? 'individual' : 'group',
        name: String(g.name || 'グループ'),
        teachers: Math.max(0, parseInt(g.teachers, 10) || 0),
        teacherNames: String(g.teacherNames || ''),
        studentIds: (Array.isArray(g.studentIds) ? g.studentIds : []).map(String)
          .filter((id) => ids.has(id) && !seen.has(id) && seen.add(id))
      }));
      return { id: String(sub.id || uid()), name: String(sub.name), allowIndividual: !!sub.allowIndividual, groups };
    });
    return {
      version: 1,
      title: typeof s.title === 'string' ? s.title : '授業グループ編成',
      students, subjects,
      activeTab: s.activeTab || null
    };
  }

  function load() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const s = normalize(JSON.parse(raw));
        if (s) return s;
      }
    } catch (e) { /* 読込失敗時は初期状態 */ }
    return createDefault();
  }

  let state = load();

  function save() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
      const d = new Date();
      $('#saveState').textContent = `自動保存 ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
    } catch (e) {
      $('#saveState').textContent = '自動保存できません（保存ファイル出力を使ってください）';
    }
  }
  function commit() { save(); render(); }

  const getSubject = (id) => state.subjects.find((s) => s.id === id);
  const activeSubject = () => (state.activeTab === OVERVIEW ? null : getSubject(state.activeTab));
  const studentMap = () => new Map(state.students.map((s) => [s.id, s]));
  const groupOf = (sub, sid) => sub.groups.find((g) => g.studentIds.includes(sid)) || null;
  const unassignedOf = (sub) => {
    const placed = new Set(sub.groups.flatMap((g) => g.studentIds));
    return state.students.filter((s) => !placed.has(s.id));
  };
  const teacherTotal = (sub) => sub.groups.reduce((a, g) => a + (g.type === 'individual' ? 1 : g.teachers), 0);

  function nextGroupName(sub, type) {
    const base = type === 'individual' ? '1対1' : 'グループ';
    const names = new Set(sub.groups.map((g) => g.name));
    let n = 1;
    while (names.has(base + circled(n))) n++;
    return base + circled(n);
  }

  /* ---------- 描画 ---------- */
  function render() {
    if (!state.activeTab || (state.activeTab !== OVERVIEW && !getSubject(state.activeTab))) {
      state.activeTab = state.subjects[0] ? state.subjects[0].id : OVERVIEW;
    }
    const t = $('#docTitle');
    if (document.activeElement !== t) t.value = state.title;
    renderTabs();
    renderRoster();
    renderBoard();
  }

  function renderTabs() {
    const html = state.subjects.map((sub) => {
      const un = state.students.length ? unassignedOf(sub).length : 0;
      return `<button type="button" class="tab ${state.activeTab === sub.id ? 'active' : ''}" data-act="tab" data-id="${sub.id}">${esc(sub.name)}${un ? `<span class="warn" title="未配置">${un}</span>` : ''}</button>`;
    }).join('');
    $('#tabs').innerHTML = html +
      `<button type="button" class="tab overview ${state.activeTab === OVERVIEW ? 'active' : ''}" data-act="tab" data-id="${OVERVIEW}">一覧表</button>` +
      `<button type="button" class="tab add" data-act="addSubject">＋ 教科追加</button>`;
  }

  function noteHTML(st, from, extraClass = '', sub = '') {
    return `<div class="note c-${st.color} ${extraClass}" data-sid="${st.id}" data-from="${from}">${esc(st.name)}${sub ? `<small>${esc(sub)}</small>` : ''}</div>`;
  }

  function renderRoster() {
    const sub = activeSubject();
    const list = state.students.map((st) => {
      if (!sub) return noteHTML(st, 'roster');
      const g = groupOf(sub, st.id);
      return noteHTML(st, 'roster', g ? 'placed' : '', g ? g.name : '未配置');
    }).join('');
    $('#roster').innerHTML = `
      <div class="roster-head">
        <h2>生徒名簿 <small>(${state.students.length}名)</small></h2>
        <button type="button" class="primary" data-act="addStudents">＋ 追加</button>
      </div>
      <p class="hint">付箋をドラッグしてグループへ移動。<br>付箋をタップすると氏名・色の変更や削除ができます。<br>ここへ戻すと「未配置」になります。</p>
      <div class="roster-list dropzone" data-gid="" data-zone="roster">
        ${list || '<div class="roster-empty">「＋追加」から生徒の氏名を入力してください。</div>'}
      </div>`;
  }

  function renderBoard() {
    const board = $('#board');
    if (state.activeTab === OVERVIEW) { board.innerHTML = overviewHTML(); return; }
    const sub = activeSubject();
    if (!sub) { board.innerHTML = '<p>教科がありません。「＋ 教科追加」から追加してください。</p>'; return; }

    const smap = studentMap();
    const un = unassignedOf(sub);
    const placed = state.students.length - un.length;
    const nGroup = sub.groups.filter((g) => g.type === 'group').length;
    const nInd = sub.groups.filter((g) => g.type === 'individual').length;

    const groupsHTML = sub.groups.map((g) => {
      const notes = g.studentIds.map((id) => smap.get(id)).filter(Boolean).map((st) => noteHTML(st, 'board')).join('');
      const isInd = g.type === 'individual';
      const teacherRow = isInd
        ? `<div class="gc-teachers">教員 <b>1</b> 名（教師1：生徒1）</div>`
        : `<div class="gc-teachers">教員
             <button type="button" data-act="tminus" data-gid="${g.id}" aria-label="教員数を減らす">−</button>
             <input type="number" min="0" max="30" value="${g.teachers}" data-field="teachers" data-gid="${g.id}" aria-label="教員数">
             <button type="button" data-act="tplus" data-gid="${g.id}" aria-label="教員数を増やす">＋</button> 名
             <span class="gc-count">生徒 ${g.studentIds.length}名</span>
           </div>`;
      return `
        <section class="group-card ${isInd ? 'type-individual' : ''}">
          <div class="gc-head">
            <input type="text" class="gc-name" value="${esc(g.name)}" data-field="name" data-gid="${g.id}" aria-label="グループ名">
            ${isInd ? '<span class="badge">1対1</span>' : ''}
            <button type="button" class="icon-btn" data-act="delGroup" data-gid="${g.id}" title="このグループを削除">×</button>
          </div>
          ${teacherRow}
          <input type="text" class="gc-tnames" value="${esc(g.teacherNames)}" data-field="teacherNames" data-gid="${g.id}" placeholder="担当教員名（任意）">
          <div class="dropzone" data-gid="${g.id}" data-type="${g.type}">
            ${notes || `<span class="dz-empty">${isInd ? '生徒1名をここへ' : 'ここへ付箋をドラッグ'}</span>`}
          </div>
        </section>`;
    }).join('');

    board.innerHTML = `
      <div class="board-toolbar">
        <h2>${esc(sub.name)}</h2>
        ${sub.allowIndividual ? '<span class="ind-flag">1対1あり</span>' : ''}
        <button type="button" data-act="editSubject">教科設定</button>
        <span class="spacer"></span>
        <button type="button" class="primary" data-act="addGroup">＋ グループ追加</button>
        ${sub.allowIndividual ? '<button type="button" data-act="addIndividual">＋ 1対1追加</button>' : ''}
        <button type="button" data-act="copyFrom">他教科からコピー</button>
        <button type="button" data-act="clearSubject">全員を未配置へ</button>
        <div class="stats">
          <span class="stat">生徒 <b>${state.students.length}</b>名</span>
          <span class="stat">配置済 <b>${placed}</b>名</span>
          <span class="stat ${un.length && state.students.length ? 'alert' : ''}">未配置 <b>${un.length}</b>名</span>
          <span class="stat">グループ <b>${nGroup}</b></span>
          ${sub.allowIndividual ? `<span class="stat">1対1 <b>${nInd}</b></span>` : ''}
          <span class="stat">教員 計<b>${teacherTotal(sub)}</b>名</span>
        </div>
      </div>
      <section class="zone-unassigned">
        <div class="zone-head">未配置（${un.length}名）</div>
        <div class="dropzone" data-gid="">
          ${un.map((st) => noteHTML(st, 'board')).join('') || '<span class="dz-empty">全員が配置されています</span>'}
        </div>
      </section>
      <div class="groups">${groupsHTML || '<p>「＋ グループ追加」でグループを作成してください。</p>'}</div>`;
  }

  function overviewHTML() {
    if (!state.students.length) return '<div class="overview-wrap"><p>生徒が登録されていません。</p></div>';
    const head = `<tr><th>No</th><th>氏名</th>${state.subjects.map((s) => `<th>${esc(s.name)}</th>`).join('')}</tr>`;
    const rows = state.students.map((st, i) => `<tr><td>${i + 1}</td><td class="name">${esc(st.name)}</td>${state.subjects.map((sub) => {
      const g = groupOf(sub, st.id);
      if (!g) return '<td class="none">未配置</td>';
      return `<td class="${g.type === 'individual' ? 'ind' : ''}">${esc(g.name)}</td>`;
    }).join('')}</tr>`).join('');
    const foot = `
      <tr><td colspan="2">グループ数</td>${state.subjects.map((s) => `<td>${s.groups.length}</td>`).join('')}</tr>
      <tr><td colspan="2">教員数 計</td>${state.subjects.map((s) => `<td>${teacherTotal(s)}</td>`).join('')}</tr>
      <tr><td colspan="2">未配置</td>${state.subjects.map((s) => `<td>${unassignedOf(s).length}</td>`).join('')}</tr>`;
    return `<div class="overview-wrap"><table class="overview-table"><thead>${head}</thead><tbody>${rows}</tbody><tfoot>${foot}</tfoot></table></div>`;
  }

  /* ---------- 生徒の移動 ---------- */
  function moveStudent(sub, sid, gid, beforeId) {
    const target = gid ? sub.groups.find((g) => g.id === gid) : null;
    if (gid && !target) return;
    if (target && target.type === 'individual' && target.studentIds.length >= 1 && !target.studentIds.includes(sid)) {
      toast('1対1のグループには生徒1名のみ配置できます');
      return;
    }
    sub.groups.forEach((g) => { g.studentIds = g.studentIds.filter((x) => x !== sid); });
    if (target) {
      const idx = beforeId ? target.studentIds.indexOf(beforeId) : -1;
      if (idx < 0) target.studentIds.push(sid);
      else target.studentIds.splice(idx, 0, sid);
    }
    commit();
  }

  /* ---------- ドラッグ（マウス・タッチ・ペン共通） ---------- */
  let drag = null;

  document.addEventListener('pointerdown', (e) => {
    const n = e.target.closest('.note');
    if (!n || (e.pointerType === 'mouse' && e.button !== 0)) return;
    drag = { sid: n.dataset.sid, el: n, x: e.clientX, y: e.clientY, started: false, ghost: null, over: null, ox: 0, oy: 0 };
  });

  document.addEventListener('pointermove', (e) => {
    if (!drag) return;
    if (!drag.started) {
      if (Math.hypot(e.clientX - drag.x, e.clientY - drag.y) < 6) return;
      if (state.activeTab === OVERVIEW) { drag = null; return; }
      drag.started = true;
      const r = drag.el.getBoundingClientRect();
      drag.ox = drag.x - r.left; drag.oy = drag.y - r.top;
      const g = drag.el.cloneNode(true);
      g.classList.add('drag-ghost');
      g.classList.remove('placed');
      g.style.width = r.width + 'px';
      document.body.appendChild(g);
      drag.ghost = g;
      drag.el.classList.add('dragging');
    }
    e.preventDefault();
    drag.ghost.style.left = (e.clientX - drag.ox) + 'px';
    drag.ghost.style.top = (e.clientY - drag.oy) + 'px';

    const el = document.elementFromPoint(e.clientX, e.clientY);
    const zone = el ? el.closest('.dropzone') : null;
    if (drag.over !== zone) {
      if (drag.over) drag.over.classList.remove('over', 'full');
      if (zone) {
        zone.classList.add('over');
        if (zone.dataset.type === 'individual' && zone.querySelector('.note') && !zone.querySelector(`[data-sid="${drag.sid}"]`)) zone.classList.add('full');
      }
      drag.over = zone;
    }
    // 画面端での自動スクロール
    if (e.clientY < 70) window.scrollBy(0, -14);
    else if (e.clientY > window.innerHeight - 70) window.scrollBy(0, 14);
  }, { passive: false });

  function endDrag(e, cancelled) {
    if (!drag) return;
    const d = drag;
    drag = null;
    if (!d.started) {
      if (!cancelled) openStudentEdit(d.sid);
      return;
    }
    if (d.ghost) d.ghost.remove();
    d.el.classList.remove('dragging');
    if (d.over) d.over.classList.remove('over', 'full');
    if (cancelled) return;

    const sub = activeSubject();
    const el = document.elementFromPoint(e.clientX, e.clientY);
    const zone = el ? el.closest('.dropzone') : null;
    if (!sub || !zone) return;
    const gid = zone.dataset.gid || null;
    let beforeId = null;
    const tn = el.closest('.note');
    if (gid && tn && zone.contains(tn) && tn.dataset.sid !== d.sid) {
      const r = tn.getBoundingClientRect();
      if (e.clientX < r.left + r.width / 2) beforeId = tn.dataset.sid;
      else {
        let nx = tn.nextElementSibling;
        while (nx && nx.dataset.sid === d.sid) nx = nx.nextElementSibling;
        beforeId = nx && nx.dataset.sid ? nx.dataset.sid : null;
      }
    }
    moveStudent(sub, d.sid, gid, beforeId);
  }
  document.addEventListener('pointerup', (e) => endDrag(e, false));
  document.addEventListener('pointercancel', (e) => endDrag(e, true));

  /* ---------- モーダル ---------- */
  const modal = $('#modal');
  function closeModal() { if (modal.open) modal.close(); modal.innerHTML = ''; }
  function openModal({ title, body, okText = 'OK', onOk, extra = [], hideOk = false }) {
    modal.innerHTML = `
      <form class="modal-form">
        <h3>${esc(title)}</h3>
        <div class="modal-body">${body}</div>
        <div class="modal-actions">
          ${extra.map((b, i) => `<button type="button" class="${b.cls || ''}" data-extra="${i}">${esc(b.label)}</button>`).join('')}
          <span class="spacer"></span>
          <button type="button" data-m="cancel">${hideOk ? '閉じる' : 'キャンセル'}</button>
          ${hideOk ? '' : `<button type="submit" class="primary">${esc(okText)}</button>`}
        </div>
      </form>`;
    const form = modal.querySelector('form');
    form.addEventListener('submit', (e) => {
      e.preventDefault();
      if (!onOk || onOk(form) !== false) closeModal();
    });
    modal.querySelector('[data-m="cancel"]').addEventListener('click', closeModal);
    extra.forEach((b, i) => {
      modal.querySelector(`[data-extra="${i}"]`).addEventListener('click', () => { if (b.onClick(form) !== false) closeModal(); });
    });
    modal.showModal();
    const first = form.querySelector('input[type="text"], textarea');
    if (first) setTimeout(() => first.focus(), 30);
  }
  modal.addEventListener('cancel', () => setTimeout(() => { modal.innerHTML = ''; }, 0));

  const swatchesHTML = (current) => `<div class="swatches">${COLORS.map((c) =>
    `<label><input type="radio" name="color" value="${c.key}" ${c.key === current ? 'checked' : ''}><span class="c-${c.key}">${c.label}</span></label>`).join('')}</div>`;

  /* ---------- 生徒 ---------- */
  function openAddStudents() {
    openModal({
      title: '生徒を追加',
      body: `
        <label class="row">氏名（1行に1名。Excelの列をそのまま貼り付けできます）
          <textarea name="names" placeholder="山梨 太郎&#10;甲府 花子&#10;…"></textarea>
        </label>
        <div>付箋の色 ${swatchesHTML('yellow')}</div>`,
      okText: '追加',
      onOk: (f) => {
        const names = f.names.value.split(/[\r\n\t,，、]+/).map((s) => s.trim()).filter(Boolean);
        if (!names.length) { toast('氏名を入力してください'); return false; }
        const color = (f.querySelector('input[name="color"]:checked') || {}).value || 'yellow';
        const exist = new Set(state.students.map((s) => s.name));
        let added = 0, skipped = 0;
        names.forEach((n) => {
          if (exist.has(n)) { skipped++; return; }
          exist.add(n);
          state.students.push({ id: uid(), name: n, color });
          added++;
        });
        commit();
        toast(`${added}名を追加しました${skipped ? `（同名${skipped}名は追加していません）` : ''}`);
      }
    });
  }

  function openStudentEdit(sid) {
    const st = state.students.find((s) => s.id === sid);
    if (!st) return;
    const idx = state.students.indexOf(st);
    openModal({
      title: '生徒の編集',
      body: `
        <label class="row">氏名 <input type="text" name="name" value="${esc(st.name)}"></label>
        <div>付箋の色 ${swatchesHTML(st.color)}</div>
        <label class="row">名簿の順番
          <select name="order">${state.students.map((s, i) => `<option value="${i}" ${i === idx ? 'selected' : ''}>${i + 1}番目</option>`).join('')}</select>
        </label>`,
      okText: '保存',
      extra: [{
        label: 'この生徒を削除', cls: 'danger',
        onClick: () => {
          if (!confirm(`「${st.name}」を削除します。全教科のグループからも外れます。よろしいですか？`)) return false;
          state.students = state.students.filter((s) => s.id !== sid);
          state.subjects.forEach((sub) => sub.groups.forEach((g) => { g.studentIds = g.studentIds.filter((x) => x !== sid); }));
          commit();
          toast('削除しました');
        }
      }],
      onOk: (f) => {
        const name = f.name.value.trim();
        if (!name) { toast('氏名を入力してください'); return false; }
        st.name = name;
        st.color = (f.querySelector('input[name="color"]:checked') || {}).value || st.color;
        const to = parseInt(f.order.value, 10);
        if (to !== idx) {
          state.students.splice(idx, 1);
          state.students.splice(to, 0, st);
        }
        commit();
      }
    });
  }

  /* ---------- 教科 ---------- */
  function openAddSubject() {
    openModal({
      title: '教科を追加',
      body: `
        <label class="row">教科名 <input type="text" name="name" placeholder="例：職業・家庭、自立活動"></label>
        <label class="check"><input type="checkbox" name="ind"> 教師と生徒の1対1パターンを使う</label>`,
      okText: '追加',
      onOk: (f) => {
        const name = f.name.value.trim();
        if (!name) { toast('教科名を入力してください'); return false; }
        if (state.subjects.some((s) => s.name === name)) { toast('同じ名前の教科があります'); return false; }
        const sub = makeSubject(name, f.ind.checked);
        state.subjects.push(sub);
        state.activeTab = sub.id;
        commit();
      }
    });
  }

  function openEditSubject() {
    const sub = activeSubject();
    if (!sub) return;
    const idx = state.subjects.indexOf(sub);
    openModal({
      title: '教科設定',
      body: `
        <label class="row">教科名 <input type="text" name="name" value="${esc(sub.name)}"></label>
        <label class="check"><input type="checkbox" name="ind" ${sub.allowIndividual ? 'checked' : ''}> 教師と生徒の1対1パターンを使う</label>
        <label class="row">タブの位置
          <select name="order">${state.subjects.map((s, i) => `<option value="${i}" ${i === idx ? 'selected' : ''}>${i + 1}番目</option>`).join('')}</select>
        </label>`,
      okText: '保存',
      extra: [{
        label: 'この教科を削除', cls: 'danger',
        onClick: () => {
          if (!confirm(`「${sub.name}」とそのグループ編成を削除します。よろしいですか？`)) return false;
          state.subjects = state.subjects.filter((s) => s.id !== sub.id);
          state.activeTab = null;
          commit();
          toast('教科を削除しました');
        }
      }],
      onOk: (f) => {
        const name = f.name.value.trim();
        if (!name) { toast('教科名を入力してください'); return false; }
        if (state.subjects.some((s) => s !== sub && s.name === name)) { toast('同じ名前の教科があります'); return false; }
        const inds = sub.groups.filter((g) => g.type === 'individual');
        if (!f.ind.checked && inds.length) {
          if (!confirm(`1対1のグループが${inds.length}つあります。削除して生徒を未配置に戻しますか？`)) return false;
          sub.groups = sub.groups.filter((g) => g.type !== 'individual');
        }
        sub.name = name;
        sub.allowIndividual = f.ind.checked;
        const to = parseInt(f.order.value, 10);
        if (to !== idx) {
          state.subjects.splice(idx, 1);
          state.subjects.splice(to, 0, sub);
        }
        commit();
      }
    });
  }

  function openCopyFrom() {
    const sub = activeSubject();
    if (!sub) return;
    const others = state.subjects.filter((s) => s !== sub);
    if (!others.length) { toast('コピー元の教科がありません'); return; }
    openModal({
      title: `他教科の編成を「${sub.name}」にコピー`,
      body: `
        <label class="row">コピー元の教科
          <select name="src">${others.map((s) => `<option value="${s.id}">${esc(s.name)}</option>`).join('')}</select>
        </label>
        <p class="note-text">現在の「${esc(sub.name)}」のグループはすべて置き換わります（グループ名・教員数・担当教員名・生徒の配置をコピーします）。</p>`,
      okText: 'コピーする',
      onOk: (f) => {
        const src = getSubject(f.src.value);
        if (!src) return false;
        sub.groups = src.groups.map((g) => ({ ...g, id: uid(), studentIds: [...g.studentIds] }));
        if (sub.groups.some((g) => g.type === 'individual') && !sub.allowIndividual) {
          sub.allowIndividual = true;
          toast('1対1グループを含むため、この教科の1対1パターンを有効にしました');
        } else toast(`「${src.name}」の編成をコピーしました`);
        commit();
      }
    });
  }

  /* ---------- 印刷 ---------- */
  function subjectPrintHTML(sub, smap) {
    const groups = sub.groups.map((g) => {
      const names = g.studentIds.map((id) => smap.get(id)).filter(Boolean);
      const t = g.type === 'individual' ? 1 : g.teachers;
      return `<div class="p-group">
        <div class="p-gname">${esc(g.name)}${g.type === 'individual' ? '（1対1）' : ''}
          <small>生徒 ${names.length}名 ／ 教員 ${t}名${g.teacherNames ? `（${esc(g.teacherNames)}）` : ''}</small>
        </div>
        <ul>${names.map((s) => `<li>${esc(s.name)}</li>`).join('') || '<li>―</li>'}</ul>
      </div>`;
    }).join('');
    const un = unassignedOf(sub);
    return `<section class="p-page">
      <p class="p-title">${esc(state.title)}</p>
      <h2>${esc(sub.name)}</h2>
      <p class="p-sum">グループ数 ${sub.groups.length} ／ 教員 計${teacherTotal(sub)}名 ／ 生徒 ${state.students.length - un.length}名配置${un.length ? `（未配置 ${un.length}名）` : ''}</p>
      <div class="p-groups">${groups}</div>
      ${un.length ? `<div class="p-unassigned">未配置：${un.map((s) => esc(s.name)).join('、')}</div>` : ''}
    </section>`;
  }

  function overviewPrintHTML() {
    const head = `<tr><th>No</th><th>氏名</th>${state.subjects.map((s) => `<th>${esc(s.name)}</th>`).join('')}</tr>`;
    const rows = state.students.map((st, i) => `<tr><td>${i + 1}</td><td class="name">${esc(st.name)}</td>${state.subjects.map((sub) => {
      const g = groupOf(sub, st.id);
      return `<td>${g ? esc(g.name) : '未配置'}</td>`;
    }).join('')}</tr>`).join('');
    const foot = `<tr><th colspan="2">教員数 計</th>${state.subjects.map((s) => `<th>${teacherTotal(s)}</th>`).join('')}</tr>`;
    return `<section class="p-page"><p class="p-title">${esc(state.title)}</p><h2>授業グループ 一覧表</h2>
      <table class="p-table"><thead>${head}</thead><tbody>${rows}</tbody><tfoot>${foot}</tfoot></table></section>`;
  }

  function openPrint() {
    const sub = activeSubject();
    openModal({
      title: '印刷',
      body: `<div class="radio-list">
        ${sub ? `<label><input type="radio" name="mode" value="current" checked> 表示中の教科（${esc(sub.name)}）</label>` : ''}
        <label><input type="radio" name="mode" value="all" ${sub ? '' : 'checked'}> 全教科（1教科1ページ）</label>
        <label><input type="radio" name="mode" value="overview"> 一覧表（生徒×教科）</label>
        <label><input type="radio" name="mode" value="everything"> 一覧表＋全教科</label>
      </div>
      <p class="note-text">印刷画面で「PDFに保存」を選ぶとPDFとして保存できます。</p>`,
      okText: '印刷する',
      onOk: (f) => {
        const mode = (f.querySelector('input[name="mode"]:checked') || {}).value;
        const smap = studentMap();
        let html = '';
        if (mode === 'current' && sub) html = subjectPrintHTML(sub, smap);
        else if (mode === 'overview') html = overviewPrintHTML();
        else if (mode === 'everything') html = overviewPrintHTML() + state.subjects.map((s) => subjectPrintHTML(s, smap)).join('');
        else html = state.subjects.map((s) => subjectPrintHTML(s, smap)).join('');
        $('#printArea').innerHTML = html;
        closeModal();
        setTimeout(() => window.print(), 150);
        return false;
      }
    });
  }

  /* ---------- 保存ファイル（JSON） ---------- */
  function download(blob, filename) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }
  const fileBase = () => (state.title || '授業グループ').replace(/[\\/:*?"<>|\s]+/g, '_');

  function saveJson() {
    const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
    download(blob, `${fileBase()}_${today()}.json`);
    toast('保存ファイルを出力しました');
  }

  function loadJsonFile(file) {
    const r = new FileReader();
    r.onload = () => {
      try {
        const s = normalize(JSON.parse(r.result));
        if (!s) throw new Error('format');
        if (!confirm('現在のデータを読み込んだファイルの内容に置き換えます。よろしいですか？')) return;
        state = s;
        commit();
        toast('保存ファイルを読み込みました');
      } catch (e) { toast('このファイルは読み込めませんでした'); }
    };
    r.readAsText(file);
  }

  /* ---------- Excel ---------- */
  function sheetNames(subjects) {
    const used = new Set(['一覧', '集計']);
    return subjects.map((s) => {
      const base = s.name.replace(/[\\/?*[\]:]/g, '_').slice(0, 28) || '教科';
      let n = base, i = 2;
      while (used.has(n)) n = `${base}(${i++})`;
      used.add(n);
      return n;
    });
  }

  function exportExcel() {
    if (typeof XLSX === 'undefined') {
      toast('Excel用ライブラリを読み込めないため、CSVで出力します');
      exportCsv();
      return;
    }
    const wb = XLSX.utils.book_new();
    const subs = state.subjects;

    // 一覧
    const listAoa = [['No', '氏名', ...subs.map((s) => s.name)],
      ...state.students.map((st, i) => [i + 1, st.name, ...subs.map((sub) => { const g = groupOf(sub, st.id); return g ? g.name : '未配置'; })])];
    const wsList = XLSX.utils.aoa_to_sheet(listAoa);
    wsList['!cols'] = [{ wch: 5 }, { wch: 16 }, ...subs.map(() => ({ wch: 13 }))];
    XLSX.utils.book_append_sheet(wb, wsList, '一覧');

    // 集計
    const sumAoa = [['タイトル', state.title], ['出力日', new Date().toLocaleDateString('ja-JP')], [],
      ['教科', 'グループ数', '1対1数', '教員数 計', '配置人数', '未配置人数'],
      ...subs.map((s) => {
        const un = unassignedOf(s).length;
        return [s.name, s.groups.filter((g) => g.type === 'group').length, s.groups.filter((g) => g.type === 'individual').length,
          teacherTotal(s), state.students.length - un, un];
      })];
    const wsSum = XLSX.utils.aoa_to_sheet(sumAoa);
    wsSum['!cols'] = [{ wch: 16 }, { wch: 12 }, { wch: 9 }, { wch: 11 }, { wch: 10 }, { wch: 11 }];
    XLSX.utils.book_append_sheet(wb, wsSum, '集計');

    // 教科ごと
    const smap = studentMap();
    const names = sheetNames(subs);
    subs.forEach((sub, i) => {
      const max = Math.max(1, ...sub.groups.map((g) => g.studentIds.length), unassignedOf(sub).length);
      const head = ['グループ名', '形態', '教員数', '担当教員', '人数', ...Array.from({ length: max }, (_, k) => `生徒${k + 1}`)];
      const rows = sub.groups.map((g) => {
        const ns = g.studentIds.map((id) => smap.get(id)).filter(Boolean).map((s) => s.name);
        return [g.name, g.type === 'individual' ? '1対1' : 'グループ', g.type === 'individual' ? 1 : g.teachers, g.teacherNames, ns.length, ...ns];
      });
      const un = unassignedOf(sub).map((s) => s.name);
      if (un.length) rows.push(['未配置', '', '', '', un.length, ...un]);
      const ws = XLSX.utils.aoa_to_sheet([head, ...rows]);
      ws['!cols'] = [{ wch: 13 }, { wch: 9 }, { wch: 7 }, { wch: 18 }, { wch: 6 }, ...Array.from({ length: max }, () => ({ wch: 12 }))];
      XLSX.utils.book_append_sheet(wb, ws, names[i]);
    });

    XLSX.writeFile(wb, `${fileBase()}_${today()}.xlsx`);
    toast('Excelファイルを出力しました');
  }

  function exportCsv() {
    const q = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
    const lines = [['No', '氏名', ...state.subjects.map((s) => s.name)].map(q).join(',')];
    state.students.forEach((st, i) => {
      lines.push([i + 1, st.name, ...state.subjects.map((sub) => { const g = groupOf(sub, st.id); return g ? g.name : '未配置'; })].map(q).join(','));
    });
    download(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv' }), `${fileBase()}_${today()}.csv`);
  }

  function importExcelFile(file) {
    if (typeof XLSX === 'undefined') { toast('Excel用ライブラリを読み込めません（インターネット接続を確認してください）'); return; }
    const r = new FileReader();
    r.onload = () => {
      try {
        const wb = XLSX.read(new Uint8Array(r.result), { type: 'array' });
        const ws = wb.Sheets['一覧'] || wb.Sheets[wb.SheetNames[0]];
        const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
        if (!aoa.length) throw new Error('empty');
        const header = aoa[0].map((h) => String(h).trim());
        const nameCol = header.indexOf('氏名');
        if (nameCol < 0) { toast('「一覧」シートに「氏名」の列が見つかりません'); return; }
        const subjCols = header.map((h, i) => ({ h, i })).filter((x) => x.i > nameCol && x.h);

        const oldColor = new Map(state.students.map((s) => [s.name, s.color]));
        const students = [];
        const rowsByStudent = [];
        aoa.slice(1).forEach((row) => {
          const name = String(row[nameCol] ?? '').trim();
          if (!name || students.some((s) => s.name === name)) return;
          const st = { id: uid(), name, color: oldColor.get(name) || 'yellow' };
          students.push(st);
          rowsByStudent.push([st, row]);
        });

        const oldSub = new Map(state.subjects.map((s) => [s.name, s]));
        const defInd = new Map(DEFAULT_SUBJECTS);
        const sNames = sheetNames(subjCols.map((c) => ({ name: c.h })));
        const subjects = subjCols.map((c, k) => {
          const prev = oldSub.get(c.h);
          const sub = { id: uid(), name: c.h, allowIndividual: prev ? prev.allowIndividual : !!defInd.get(c.h), groups: [] };
          const sws = wb.Sheets[sNames[k]];
          if (sws) {
            XLSX.utils.sheet_to_json(sws, { header: 1, defval: '' }).slice(1).forEach((row) => {
              const gname = String(row[0] ?? '').trim();
              if (!gname || gname === '未配置' || sub.groups.some((g) => g.name === gname)) return;
              const isInd = String(row[1]).trim() === '1対1';
              sub.groups.push({ id: uid(), type: isInd ? 'individual' : 'group', name: gname,
                teachers: isInd ? 1 : Math.max(0, parseInt(row[2], 10) || 0), teacherNames: String(row[3] ?? ''), studentIds: [] });
            });
          }
          rowsByStudent.forEach(([st, row]) => {
            const v = String(row[c.i] ?? '').trim();
            if (!v || v === '未配置') return;
            let g = sub.groups.find((x) => x.name === v);
            if (!g) {
              const isInd = v.startsWith('1対1');
              g = { id: uid(), type: isInd ? 'individual' : 'group', name: v, teachers: 1, teacherNames: '', studentIds: [] };
              sub.groups.push(g);
            }
            g.studentIds.push(st.id);
          });
          sub.groups.forEach((g) => { if (g.type === 'individual' && g.studentIds.length > 1) g.type = 'group'; });
          if (sub.groups.some((g) => g.type === 'individual')) sub.allowIndividual = true;
          return sub;
        });

        if (!confirm(`Excelから 生徒${students.length}名・${subjects.length}教科 を読み込み、現在のデータを置き換えます。よろしいですか？`)) return;
        let title = state.title;
        const sumWs = wb.Sheets['集計'];
        if (sumWs) {
          const s = XLSX.utils.sheet_to_json(sumWs, { header: 1, defval: '' });
          if (s[0] && String(s[0][0]).trim() === 'タイトル' && s[0][1]) title = String(s[0][1]);
        }
        state = { version: 1, title, students, subjects, activeTab: null };
        commit();
        toast('Excelを読み込みました');
      } catch (e) {
        toast('Excelファイルを読み込めませんでした');
      }
    };
    r.readAsArrayBuffer(file);
  }

  /* ---------- 初期化 ---------- */
  function openReset() {
    openModal({
      title: '初期化',
      body: `<label class="check"><input type="checkbox" name="keep" checked> 生徒名簿は残す</label>
        <p class="note-text">教科とグループ編成を初期状態（9教科・各2グループ）に戻します。必要であれば先に「保存ファイル出力」をしてください。</p>`,
      okText: '初期化する',
      onOk: (f) => {
        const keep = f.keep.checked ? state.students : [];
        const title = state.title;
        state = createDefault();
        state.students = keep;
        state.title = title;
        commit();
        toast('初期化しました');
      }
    });
  }

  /* ---------- イベント ---------- */
  document.addEventListener('click', (e) => {
    const b = e.target.closest('[data-act]');
    if (!b) return;
    const act = b.dataset.act;
    const sub = activeSubject();
    const g = sub && b.dataset.gid ? sub.groups.find((x) => x.id === b.dataset.gid) : null;

    switch (act) {
      case 'tab': state.activeTab = b.dataset.id; commit(); window.scrollTo(0, 0); break;
      case 'addSubject': openAddSubject(); break;
      case 'editSubject': openEditSubject(); break;
      case 'addStudents': openAddStudents(); break;
      case 'addGroup': if (sub) { sub.groups.push(makeGroup('group', nextGroupName(sub, 'group'))); commit(); } break;
      case 'addIndividual': if (sub) { sub.groups.push(makeGroup('individual', nextGroupName(sub, 'individual'))); commit(); } break;
      case 'delGroup':
        if (g && (!g.studentIds.length || confirm(`「${g.name}」を削除します。所属している生徒は未配置に戻ります。よろしいですか？`))) {
          sub.groups = sub.groups.filter((x) => x !== g);
          commit();
        }
        break;
      case 'tminus': if (g) { g.teachers = Math.max(0, g.teachers - 1); commit(); } break;
      case 'tplus': if (g) { g.teachers = Math.min(30, g.teachers + 1); commit(); } break;
      case 'copyFrom': openCopyFrom(); break;
      case 'clearSubject':
        if (sub && confirm(`「${sub.name}」の全員を未配置に戻します（グループは残ります）。よろしいですか？`)) {
          sub.groups.forEach((x) => { x.studentIds = []; });
          commit();
        }
        break;
      case 'print': openPrint(); break;
      case 'exportExcel': exportExcel(); break;
      case 'importExcel': $('#fileExcel').click(); break;
      case 'saveJson': saveJson(); break;
      case 'loadJson': $('#fileJson').click(); break;
      case 'reset': openReset(); break;
    }
  });

  // グループ名・担当教員名・教員数の入力
  document.addEventListener('input', (e) => {
    const t = e.target;
    if (t.id === 'docTitle') { state.title = t.value; save(); return; }
    const sub = activeSubject();
    if (!sub || !t.dataset.field || !t.dataset.gid) return;
    const g = sub.groups.find((x) => x.id === t.dataset.gid);
    if (!g) return;
    if (t.dataset.field === 'teachers') g.teachers = Math.max(0, Math.min(30, parseInt(t.value, 10) || 0));
    else g[t.dataset.field] = t.value;
    save();
  });
  document.addEventListener('change', (e) => {
    const t = e.target;
    if (t.dataset && t.dataset.field) {
      const sub = activeSubject();
      const g = sub && sub.groups.find((x) => x.id === t.dataset.gid);
      if (g && t.dataset.field === 'name' && !t.value.trim()) g.name = nextGroupName(sub, g.type);
      render();
    }
  });
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && e.target.matches('.gc-name, .gc-tnames, .gc-teachers input, #docTitle')) e.target.blur();
  });

  $('#fileJson').addEventListener('change', (e) => { const f = e.target.files[0]; if (f) loadJsonFile(f); e.target.value = ''; });
  $('#fileExcel').addEventListener('change', (e) => { const f = e.target.files[0]; if (f) importExcelFile(f); e.target.value = ''; });
  window.addEventListener('afterprint', () => { $('#printArea').innerHTML = ''; });

  render();
})();
