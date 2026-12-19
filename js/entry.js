// ── ENTRY SCREEN (Nhân viên) ───────────────────────────────
let currentResult = null;
let isSending = false;

// Gửi lại tối đa 3 lần/ngày, mỗi lần cách nhau ít nhất 5 phút —
// chặn double-tap/spam nhưng vẫn cho công nhân tự sửa khi gõ sai (không cần báo Giám sát mỗi lần).
const MAX_SUBMIT_COUNT = 3;
const MIN_SUBMIT_GAP_MS = 5 * 60 * 1000;

// Mã khẩn cấp — Tim chốt 2026-07-27 sau sự cố Phong bị kẹt nút Gửi (2 task
// trùng id, xem _Giao Bang.md 2026-07-27): giữ NGUYÊN yêu cầu "phải điền đủ
// mới gửi được" cho luồng bình thường, nhưng mở thêm lối thoát khi app bị lỗi
// chặn sai. KHÔNG phải bảo mật thật — chỉ là "khoá nhẹ" bắt công nhân PHẢI
// hỏi Tim trước khi bấm (Tim tự cân nhắc có cho qua không), có dấu vết lại
// trong currentResult.emergency để Tim/Cod rà soát sau. Tim tự tính nhẩm mỗi
// ngày, không cần lưu ở đâu: ngày - tháng + năm(2 số) của ngày kế hoạch,
// vd 27/07/2026 → 27-7+26 = 46.
function emergencyCode(dateStr) {
  const [y, m, d] = (dateStr || today()).split('-').map(Number);
  const raw = d - m + (y % 100);
  return String(((raw % 100) + 100) % 100).padStart(2, '0');
}

// Endpoint Apps Script (Google Sheet). Để rỗng "" = tắt, dùng Web Share như cũ.
const SHEET_ENDPOINT = "https://script.google.com/macros/s/AKfycbzu8JigHnQszScbRmBEfrrDwR4XuCQl7rmaJiFNpYsd2OxgF3LqfDpi2n8cn5pM6Zrr4Q/exec";

// Canary rollout chống nhập sai LSX ở "Tự thêm" — mở rộng dần, xoá khi áp dụng cho tất cả
const STRICT_LSX_WORKERS = ['Phong'];

function initEntry() {
  // Nếu không có date từ URL param thì dùng hôm nay
  const date = state.date || today();
  state.date = date;

  // Try load plan (from URL already saved, or localStorage)
  const plan = loadPlan(date);
  state.plan = plan;

  renderNamePicker(date, plan);
  document.getElementById('entry-date-lbl').textContent = fmtDate(date);
}

// ── Name picker ───────────────────────────────────────────────
function renderNamePicker(date, plan) {
  const wrap = document.getElementById('name-picker-wrap');
  const taskArea = document.getElementById('worker-task-area');

  if (!plan) {
    wrap.innerHTML = `<div class="empty"><div class="empty-icon">📭</div>
      <p>Chưa có kế hoạch ngày <strong>${fmtDate(date)}</strong>.<br>
      Quét QR từ Tim hoặc chờ Tim nhập kế hoạch.</p></div>`;
    taskArea.innerHTML = '';
    return;
  }

  const nameGrid = `<div class="name-grid" id="name-grid">
    ${WORKERS.map(n => `<button class="name-btn" data-name="${n}" onclick="selectWorker('${n}')">${n}</button>`).join('')}
  </div>`;
  wrap.innerHTML = nameGrid;
  taskArea.innerHTML = '';

  // Auto-select if only 1 worker on plan
  const uniqueWorkers = [...new Set(plan.tasks.map(t => t.nguoi))];
  if (uniqueWorkers.length === 1) selectWorker(uniqueWorkers[0]);
}

function selectWorker(name) {
  state.workerName = name;
  document.querySelectorAll('.name-btn').forEach(b => {
    b.classList.toggle('active', b.dataset.name === name);
  });

  const plan = state.plan;
  const myTasks = plan ? plan.tasks.filter(t => t.nguoi === name) : [];

  // Load or init result
  currentResult = loadResult(state.date, name) || {
    date: state.date,
    nguoi: name,
    submitted: false,
    results: myTasks.map(t => ({
      task_id: t.id,
      be_cap: t.be_cap || '',
      lsx: t.lsx,
      mo_ta: t.mo_ta,
      dvt: t.dvt,
      cong: t.cong,
      be_nhan: t.be_nhan,
      luong_dk: t.luong_dk,
      status: 'pending',  // pending | done | partial | skip
      luong_tt: t.luong_dk || 0,
      be_nhan: t.be_nhan || '',
      so_lo: '',
      ghi_chu: ''
    }))
  };

  renderWorkerTasks(name, myTasks);
}

// ── Nhóm lệnh theo dãy kéo rút ─────────────────────────────────
// Tim 04/12: Hà phản ánh lệnh sản xuất không xếp theo thứ tự dãy —
// xếp lại theo dãy 1→10, cuộn gọn (collapsible) từng dãy, lệnh
// không thuộc dãy nào (C040/C010/C020/C070...) dồn vào mục cuối.
function getTaskDay(task) {
  const m = /dãy\s*(\d+)/i.exec(task.mo_ta || '');
  return m ? parseInt(m[1], 10) : null;
}

function groupTasksByDay(tasks) {
  const byDay = new Map();
  const others = [];
  tasks.forEach(t => {
    const day = getTaskDay(t);
    if (day === null) { others.push(t); return; }
    if (!byDay.has(day)) byDay.set(day, []);
    byDay.get(day).push(t);
  });
  const groups = [...byDay.keys()].sort((a, b) => a - b)
    .map(day => ({ key: 'd' + day, label: `Dãy ${day}`, icon: '🔗', tasks: byDay.get(day) }));
  if (others.length) groups.push({ key: 'other', label: 'Việc khác', icon: '📦', tasks: others });
  return groups;
}

function dayGroupCountLabel(groupTasks) {
  const done = groupTasks.filter(t => {
    const r = currentResult.results.find(r => r.task_id === t.id);
    return r && r.status !== 'pending';
  }).length;
  return `${done}/${groupTasks.length}`;
}

function toggleDayGroup(key) {
  const body = document.getElementById('daybody-' + key);
  const chev = document.getElementById('daychev-' + key);
  if (!body) return;
  const open = body.style.display !== 'none';
  body.style.display = open ? 'none' : '';
  if (chev) chev.textContent = open ? '▸' : '▾';
}

// ── Render 1 task card (worker) ─────────────────────────────────
function renderTaskCardHTML(task) {
  const res = currentResult.results.find(r => r.task_id === task.id) || {};
  const st  = res.status || 'pending';
  const capFlow = task.be_cap
    ? `<span class="w-be">${task.be_cap}</span><span class="w-arrow">→</span>` : '';

  const isPx = isPendingProductCode(task.lsx);
  const curLsx = res.lsx || task.lsx;
  const curBeNhan = res.be_nhan || task.be_nhan || '';
  const pxFinalized = isPx && !isPendingProductCode(curLsx);
  const lsxEditable = true;   // tất cả LSX sửa được (trước chỉ Mien/S_dao_tron)

  return `<div class="w-card ${st !== 'pending' ? st : ''} ${task.worker_added ? 'worker-added' : ''} ${isPx ? 'px-card' : ''}" id="wcard-${task.id}">
      ${lsxEditable
        ? `<input type="text" class="w-lsx-edit" id="lsx-display-${task.id}" autocomplete="off"
             style="text-transform:uppercase" value="${curLsx}" title="Bấm để sửa nếu mã LSX sai"
             onchange="setLsx('${task.id}', this.value)">`
        : `<div class="w-lsx" id="lsx-display-${task.id}">${curLsx}</div>`}
      ${isPx ? `<div class="px-state ${pxFinalized ? 'px-done' : 'px-pending'}" id="pxstate-${task.id}">
        ${pxFinalized ? '✅ Đã đấu bể ' + curBeNhan : '⏳ Tạm ở bể trổ — chưa đấu TP'}
      </div>` : ''}
      <div class="w-desc">${task.mo_ta}</div>
      <div class="w-flow-col">
        <div class="w-loc-row">
          <span class="w-loc-label">🏺 Nơi cấp</span>
          <input type="text" class="w-loc-input" id="becap-${task.id}"
            placeholder="Bỏ trống nếu không có" list="be-datalist"
            autocomplete="off"
            value="${res.be_cap || task.be_cap || ''}"
            onchange="setBeCap('${task.id}', this.value)">
        </div>
        ${isPx ? `
        <div style="font-size:11px;color:#a855f7;font-weight:600;margin-bottom:4px">📦 Nơi đến — chọn nhanh:</div>
        <div class="tp-grid" id="tpgrid-${task.id}">
          ${['L113','L114','L133','L134','L138','L213'].map((be,i)=>`
            <button class="tp-btn ${curBeNhan===be?'tp-sel':''}" onclick="pickTP('${task.id}','${be}',${i+1})">${be}<br><small>x=${i+1}</small></button>
          `).join('')}
          <button class="tp-btn ${curBeNhan.startsWith('T')?'tp-t':''}" id="tbtn-${task.id}" onclick="pickT('${task.id}')">Txxx<br><small>tại trổ</small></button>
          <button class="tp-btn" onclick="clearTP('${task.id}')">✕<br><small>xóa</small></button>
        </div>` : ''}
        <div class="w-loc-row">
          <span class="w-loc-label">📦 Nơi nhận</span>
          <input type="text" class="w-loc-input" id="benhan-${task.id}"
            placeholder="${isPx ? 'L113, L114... hoặc Txxx' : 'Bể nhận'}" list="be-datalist"
            autocomplete="off" style="text-transform:uppercase"
            value="${curBeNhan}"
            onchange="${isPx ? `onPxBeNhan('${task.id}',this.value)` : `setBeNhan('${task.id}',this.value)`}">
        </div>
        <div class="w-loc-row" style="margin-top:2px">
          <span class="w-loc-label">📋 Số lô</span>
          <input type="text" class="w-loc-input" id="lo-${task.id}"
            placeholder="Tùy chọn" autocomplete="off"
            value="${res.so_lo||''}"
            onchange="setLo('${task.id}', this.value)">
        </div>
        <div style="font-size:11px;color:#94a3b8;margin-top:4px">DK: ${task.luong_dk ? task.luong_dk.toLocaleString()+' '+task.dvt : '—'}</div>
      </div>

      <div class="w-status-row">
        <button class="w-status-btn ${st==='done'?'sel-done':''}"
          onclick="setStatus('${task.id}','done')">✅<span class="w-status-label">Xong</span></button>
        <button class="w-status-btn ${st==='partial'?'sel-partial':''}"
          onclick="setStatus('${task.id}','partial')">⚠️<span class="w-status-label">Một phần</span></button>
        <button class="w-status-btn ${st==='skip'?'sel-skip':''}"
          onclick="setStatus('${task.id}','skip')">❌<span class="w-status-label">Bỏ qua</span></button>
      </div>

      ${st !== 'skip' ? `
      <div class="w-qty-row">
        <input type="number" inputmode="numeric" id="qty-${task.id}"
          value="${res.luong_tt || task.luong_dk || ''}"
          placeholder="${task.luong_dk || 0}"
          onchange="setQty('${task.id}', this.value)">
        <span class="dvt">${task.dvt || 'lít'}</span>
      </div>` : ''}

      <div class="w-note">
        <input type="text" id="note-${task.id}" placeholder="Ghi chú (nếu có)"
          value="${res.ghi_chu || ''}"
          onchange="setNote('${task.id}', this.value)">
      </div>
    </div>`;
}

// ── Render worker task cards ──────────────────────────────────
function renderWorkerTasks(name, tasks) {
  const wrap = document.getElementById('worker-task-area');

  if (tasks.length === 0) {
    wrap.innerHTML = `
      <button class="btn btn-outline" onclick="openAddLSX()"
        style="width:100%;border-color:#3b82f6;color:#1e40af;margin-bottom:12px">
        ➕ Thêm lệnh sản xuất
      </button>
      <div class="empty"><div class="empty-icon">✌️</div>
        <p>Không có lệnh nào được giao cho <strong>${name}</strong> hôm nay.<br>
        Bấm nút trên để tự thêm lệnh.</p>
      </div>`;
    return;
  }

  const done   = currentResult.results.filter(r => r.status === 'done').length;
  const total  = tasks.length;
  const partial = currentResult.results.filter(r => r.status === 'partial').length;
  const skip   = currentResult.results.filter(r => r.status === 'skip').length;

  let html = `
    <button class="btn btn-outline" onclick="openAddLSX()"
      style="width:100%;border-color:#3b82f6;color:#1e40af;margin-bottom:12px">
      ➕ Thêm lệnh sản xuất
    </button>
    <div class="worker-header">
      <div>
        <div class="wh-name">👷 ${name}</div>
        <div class="wh-date">${fmtDate(state.date)}</div>
      </div>
      <div class="wh-count">${done}/${total} xong</div>
    </div>
    <div class="stats-bar">
      <div class="stat-box"><div class="sv sv-green">${done}</div><div class="sl">✅ Xong</div></div>
      <div class="stat-box"><div class="sv sv-amber">${partial}</div><div class="sl">⚠️ Một phần</div></div>
      <div class="stat-box"><div class="sv sv-red">${skip}</div><div class="sl">❌ Bỏ qua</div></div>
    </div>`;

  const dayGroups = groupTasksByDay(tasks);
  dayGroups.forEach(g => {
    html += `<div class="day-group">
      <button class="day-group-hdr" onclick="toggleDayGroup('${g.key}')">
        <span class="day-chev" id="daychev-${g.key}">▸</span>
        <span class="day-title">${g.icon} ${g.label}</span>
        <span class="day-count" id="daycount-${g.key}">${dayGroupCountLabel(g.tasks)}</span>
      </button>
      <div class="day-group-body" id="daybody-${g.key}" style="display:none">
        ${g.tasks.map(renderTaskCardHTML).join('')}
      </div>
    </div>`;
  });

  // Send button (nút Thêm LSX đã ở trên cùng)
  const allDone = currentResult.results.every(r => r.status !== 'pending');
  html += `<div style="margin-top:16px;display:flex;flex-direction:column;gap:10px">
    ${renderSubmitButtonHTML()}
    ${allDone ? '' : `
    <p style="font-size:11px;color:#94a3b8;text-align:center">Điền xong tất cả task rồi bấm Gửi</p>
    <button onclick="submitResultEmergency()" style="background:#fff;border:1.5px dashed #f59e0b;color:#92400e;border-radius:10px;padding:10px;font-size:12.5px;font-weight:700;cursor:pointer">
      🆘 Đã điền hết mà vẫn báo lỗi? Gửi khẩn cấp (cần mã Tim cho)
    </button>`}
  </div>`;

  wrap.innerHTML = html;
}

// ── Status / Qty / Note setters ───────────────────────────────
function setStatus(taskId, status) {
  const res = currentResult.results.find(r => r.task_id === taskId);
  if (!res) return;
  res.status = status;
  if (status === 'skip') res.luong_tt = 0;
  saveResult(currentResult);

  // Update chỉ card này — tránh re-render 78 cards
  const card = document.getElementById('wcard-' + taskId);
  if (!card) return;

  // Cập nhật class card
  card.className = `w-card ${status !== 'pending' ? status : ''} ${card.classList.contains('worker-added') ? 'worker-added' : ''}`;

  // Cập nhật nút status
  const selMap = { done:'sel-done', partial:'sel-partial', skip:'sel-skip' };
  card.querySelectorAll('.w-status-btn').forEach(btn => {
    btn.classList.remove('sel-done','sel-partial','sel-skip');
    if (btn.getAttribute('onclick')?.includes(`'${status}'`)) {
      btn.classList.add(selMap[status]);
    }
  });

  // Qty row: skip → ẩn, khác → hiện
  const qtyRow = card.querySelector('.w-qty-row');
  if (qtyRow) qtyRow.style.display = status === 'skip' ? 'none' : '';

  // Cập nhật số đếm trên header của dãy chứa card này
  const dayBody = card.closest('.day-group-body');
  if (dayBody) {
    const countEl = document.getElementById('daycount-' + dayBody.id.replace('daybody-', ''));
    if (countEl) {
      const cardsInGroup = dayBody.querySelectorAll('.w-card');
      const doneInGroup = dayBody.querySelectorAll('.w-card.done,.w-card.partial,.w-card.skip').length;
      countEl.textContent = `${doneInGroup}/${cardsInGroup.length}`;
    }
  }

  // Cập nhật stats header
  const plan = state.plan;
  const myTasks = plan.tasks.filter(t => t.nguoi === state.workerName);
  const done    = currentResult.results.filter(r => r.status === 'done').length;
  const partial = currentResult.results.filter(r => r.status === 'partial').length;
  const skip2   = currentResult.results.filter(r => r.status === 'skip').length;
  const whCount = document.querySelector('.wh-count');
  if (whCount) whCount.textContent = `${done}/${myTasks.length} xong`;
  const svs = document.querySelectorAll('.sv');
  if (svs[0]) svs[0].textContent = done;
  if (svs[1]) svs[1].textContent = partial;
  if (svs[2]) svs[2].textContent = skip2;
}

function setQty(taskId, val) {
  const res = currentResult.results.find(r => r.task_id === taskId);
  if (res) { res.luong_tt = parseInt(val) || 0; saveResult(currentResult); }
}

function setNote(taskId, val) {
  const res = currentResult.results.find(r => r.task_id === taskId);
  if (res) { res.ghi_chu = val; saveResult(currentResult); }
}

function setBeCap(taskId, val) {
  const res = currentResult.results.find(r => r.task_id === taskId);
  if (res) { res.be_cap = val.trim().toUpperCase(); saveResult(currentResult); }
}

function setBeNhan(taskId, val) {
  const res = currentResult.results.find(r => r.task_id === taskId);
  if (res) { res.be_nhan = val.trim().toUpperCase(); saveResult(currentResult); }
}

function setLsx(taskId, val) {
  const res = currentResult.results.find(r => r.task_id === taskId);
  if (res) { res.lsx = resolveProductCode(val, res.be_nhan); saveResult(currentResult); }
}

// ── Px task helpers ───────────────────────────────────────────
const TP_MAP = {
  'L113':'1','L114':'2','L133':'3','L134':'4','L138':'5','L213':'6'
};

function pxNewLsx(baseLsx, x) {
  // Px10 + x=1 → P110 | Px20 + x=2 → P220
  const day = baseLsx[2]; // '1'..'9', 'X' (dãy 10)
  return `P${x}${day}0`;
}

function updatePxCard(taskId, beNhan, newLsx) {
  const res = currentResult.results.find(r => r.task_id === taskId);
  if (!res) return;
  res.be_nhan = beNhan;
  res.lsx     = newLsx;
  saveResult(currentResult);
  // Cập nhật hiển thị LSX (ô LSX giờ là input editable → set .value; fallback textContent)
  const el = document.getElementById('lsx-display-' + taskId);
  if (el) { if (el.tagName === 'INPUT') el.value = newLsx; else el.textContent = newLsx; }
  // Cập nhật nhãn trạng thái tạm/đã đấu
  const task = state.plan?.tasks.find(t => t.id === taskId);
  const stateEl = document.getElementById('pxstate-' + taskId);
  if (stateEl && task) {
    const finalized = !isPendingProductCode(newLsx);
    stateEl.className = 'px-state ' + (finalized ? 'px-done' : 'px-pending');
    stateEl.textContent = finalized ? `✅ Đã đấu bể ${beNhan}` : '⏳ Tạm ở bể trổ — chưa đấu TP';
  }
  // Highlight nút đã chọn
  const grid = document.getElementById('tpgrid-' + taskId);
  if (grid) {
    grid.querySelectorAll('.tp-btn').forEach(b => b.classList.remove('tp-sel','tp-t'));
    grid.querySelectorAll('.tp-btn').forEach(b => {
      if (b.textContent.includes(beNhan)) b.classList.add('tp-sel');
    });
    if (beNhan.startsWith('T')) {
      const tbtn = document.getElementById('tbtn-' + taskId);
      if (tbtn) tbtn.classList.add('tp-t');
    }
  }
}

function pickTP(taskId, be, x) {
  const res = currentResult.results.find(r => r.task_id === taskId);
  if (!res) return;
  const baseLsx = res.lsx.startsWith('P') ? res.lsx : res.lsx; // giữ base từ plan
  const task = state.plan?.tasks.find(t => t.id === taskId);
  const base = task?.lsx || res.lsx;
  const newLsx = pxNewLsx(base, String(x));
  document.getElementById('benhan-' + taskId).value = be;
  updatePxCard(taskId, be, newLsx);
}

function pickT(taskId) {
  const inp = document.getElementById('benhan-' + taskId);
  inp.value = '';
  inp.placeholder = 'T... (nhập số bể trổ)';
  inp.focus();
  const task = state.plan?.tasks.find(t => t.id === taskId);
  const baseLsx = task?.lsx || 'Px?0';
  updatePxCard(taskId, '', baseLsx);
  const grid = document.getElementById('tpgrid-' + taskId);
  if (grid) {
    grid.querySelectorAll('.tp-btn').forEach(b => b.classList.remove('tp-sel','tp-t'));
    const tbtn = document.getElementById('tbtn-' + taskId);
    if (tbtn) tbtn.classList.add('tp-t');
  }
}

function clearTP(taskId) {
  document.getElementById('benhan-' + taskId).value = '';
  const task = state.plan?.tasks.find(t => t.id === taskId);
  const baseLsx = task?.lsx || 'Px?0';
  updatePxCard(taskId, '', baseLsx);
}

function onPxBeNhan(taskId, val) {
  val = val.trim().toUpperCase();
  const task = state.plan?.tasks.find(t => t.id === taskId);
  const baseLsx = task?.lsx || 'Px?0';
  const x = TP_MAP[val];
  if (x) {
    updatePxCard(taskId, val, pxNewLsx(baseLsx, x));
  } else {
    updatePxCard(taskId, val, baseLsx);
  }
}

function setLo(taskId, val) {
  const res = currentResult.results.find(r => r.task_id === taskId);
  if (res) { res.so_lo = val.trim(); saveResult(currentResult); }
}

// ── Submit / Share ────────────────────────────────────────────

// Tô màu theo số lần gửi — phát hiện ngay khi rà Sheet (lần 1 xanh, 2 vàng, 3 đỏ = hết lượt).
function submitCountStyle(count) {
  if (currentResult && currentResult.send_error && count < MAX_SUBMIT_COUNT)
    return { bg: '#fee2e2', color: '#991b1b', label: '🔴 CHƯA GỬI ĐƯỢC — bấm để gửi lại', disabled: false };
  if (!count) return { bg: '', color: '', label: '📤 Gửi kết quả cho Giám sát', disabled: false };
  if (count === 1) return { bg: '#dcfce7', color: '#166534', label: '✅ Đã gửi (lần 1/3) — bấm lại nếu cần sửa', disabled: false };
  if (count === 2) return { bg: '#fef9c3', color: '#854d0e', label: '⚠️ Đã gửi (lần 2/3) — bấm lại nếu cần sửa', disabled: false };
  return { bg: '#fee2e2', color: '#991b1b', label: '🔴 Đã gửi đủ 3/3 lần — có sai sót báo Giám sát', disabled: true };
}

function renderSubmitButtonHTML() {
  const count = currentResult.submit_count || 0;
  const st = submitCountStyle(count);
  const styleAttr = count ? `style="background:${st.bg};color:${st.color};border-color:${st.color}${st.disabled ? ';cursor:not-allowed;opacity:.7' : ''}"` : '';
  return `<button id="btn-submit-result" class="btn btn-success" ${styleAttr} onclick="submitResult()" ${st.disabled ? 'disabled' : ''}>
    ${st.label}
  </button>
  <div id="submit-status" style="${currentResult.send_error ? '' : 'display:none;'}margin-top:6px;padding:8px 10px;border-radius:8px;background:#fee2e2;color:#991b1b;font-size:13px;font-weight:600">${submitErrorText()}</div>`;
}

// Cập nhật nút tại chỗ trong lúc/sau khi gửi — không cần render lại cả danh sách task.
function setSubmitButtonState(mode) {
  const btn = document.getElementById('btn-submit-result');
  if (!btn) return;
  if (mode === 'sending') {
    btn.disabled = true;
    btn.style.opacity = '.55';
    btn.style.cursor = 'not-allowed';
    btn.textContent = '⏳ Đang gửi...';
    return;
  }
  const st = submitCountStyle(currentResult.submit_count || 0);
  btn.disabled = st.disabled;
  btn.style.opacity = st.disabled ? '.7' : '';
  btn.style.cursor = st.disabled ? 'not-allowed' : '';
  btn.style.background = st.bg;
  btn.style.color = st.color;
  btn.style.borderColor = st.color;
  btn.textContent = st.label;
  const box = document.getElementById('submit-status');
  if (box) {
    box.style.display = currentResult.send_error ? '' : 'none';
    box.textContent = submitErrorText();
  }
}

function submitErrorText() {
  const e = currentResult && currentResult.send_error;
  if (!e) return '';
  const t = new Date(e.at).toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
  return `❌ CHƯA GỬI ĐƯỢC (lúc ${t}). Lý do: ${e.reason}. Dữ liệu vẫn còn trong máy — bấm nút đỏ để gửi lại khi có mạng.`;
}

function submitResult() {
  if (!currentResult) return;
  if (isSending) return; // chặn double-tap trong lúc fetch() đang chạy

  const count = currentResult.submit_count || 0;

  if (count >= MAX_SUBMIT_COUNT) {
    toast(`⚠️ Đã gửi đủ ${MAX_SUBMIT_COUNT} lần — có sai sót báo Giám sát xử lý`);
    return;
  }

  if (count > 0 && currentResult.submitted_at) {
    const elapsed = Date.now() - new Date(currentResult.submitted_at).getTime();
    if (elapsed < MIN_SUBMIT_GAP_MS) {
      const waitMin = Math.ceil((MIN_SUBMIT_GAP_MS - elapsed) / 60000);
      toast(`⏳ Vừa gửi xong — đợi thêm ${waitMin} phút rồi gửi lại`);
      return;
    }
  }

  const pending = currentResult.results.filter(r => r.status === 'pending');
  if (pending.length > 0) {
    // Nêu RÕ tên/bể từng task còn thiếu (không chỉ đếm số) — Tim chốt
    // 2026-07-27: cảnh báo phải chỉ đúng job nào lỗi để công nhân tìm nhanh.
    const ten = pending.slice(0, 3).map(r => `${r.lsx}${r.be_nhan ? ' (' + r.be_nhan + ')' : ''}`).join(', ');
    const con = pending.length > 3 ? ` +${pending.length - 3} nữa` : '';
    toast(`⚠️ Còn ${pending.length} task chưa điền: ${ten}${con}`);
    return;
  }

  // Chặn gửi khi còn task "đấu bể TP" (Px_rut_kiet) CHƯA CHỌN GÌ CẢ —
  // tránh mã tạm (Px10, Px20...) bị gửi thẳng lên Sheet như dữ liệu thật (xem row 1445, Ha, 2026-07-11).
  // Chọn Txxx (tạm chứa tại bể trổ) là kết quả hợp lệ, không đấu TP thật — chỉ chặn khi be_nhan
  // vẫn còn rỗng hoặc còn nguyên placeholder "Bể TP" từ kế hoạch (nghĩa là chưa bấm chọn gì).
  const unresolvedPx = currentResult.results.filter(r => {
    r.lsx = resolveProductCode(r.lsx, r.be_nhan);
    if (r.status === 'skip' || !isPendingProductCode(r.lsx)) return false;
    return !/^T\d{3}$/i.test(r.be_nhan || '');
  });
  if (unresolvedPx.length > 0) {
    const ten = unresolvedPx.slice(0, 3).map(r => r.lsx).join(', ');
    toast(`⚠️ Còn ${unresolvedPx.length} lệnh "đấu bể TP" chưa chọn nơi đến (${ten}) — bấm nút bể ở trên`);
    return;
  }

  doSubmit(false);
}

// Nút khẩn cấp — Tim chốt 2026-07-27 (xem ghi chú tại emergencyCode() phía
// trên): dùng khi app chặn gửi SAI (bug hệ thống, vd trùng id từng xảy ra với
// Phong 27/07) dù công nhân tin là đã điền hết. KHÔNG thay thế luồng bình
// thường — vẫn phải hỏi Tim lấy mã mỗi lần, có ghi chú lý do + đếm số task
// còn "pending" thật tại thời điểm gửi để Tim/Cod rà soát lại sau.
function submitResultEmergency() {
  if (!currentResult) return;
  if (isSending) return;

  const count = currentResult.submit_count || 0;
  if (count >= MAX_SUBMIT_COUNT) {
    toast(`⚠️ Đã gửi đủ ${MAX_SUBMIT_COUNT} lần — có sai sót báo Giám sát xử lý`);
    return;
  }

  const ma = prompt('🆘 Gửi khẩn cấp\n\nGọi Tim xin mã 2 số rồi nhập vào đây:');
  if (ma === null) return; // huỷ, không gửi
  if (ma.trim() !== emergencyCode(currentResult.date)) {
    toast('❌ Mã không đúng — gọi lại hỏi Tim');
    return;
  }

  const lyDo = prompt('Lý do gửi khẩn cấp (vd: đã điền hết nhưng app vẫn báo thiếu):') || '';
  const pending = currentResult.results.filter(r => r.status === 'pending');
  currentResult.emergency = true;
  currentResult.emergency_reason = lyDo;
  currentResult.emergency_pending_count = pending.length;

  doSubmit(true);
}

// ── Gửi lên Google Sheet: mã lượt gửi + tự gửi lại + lý do lỗi rõ ràng ──
const SEND_ATTEMPTS = 3;
const SEND_TIMEOUT_MS = 20000;
const SEND_RETRY_DELAYS_MS = [2000, 5000];

function simpleHash(str) {
  let h = 5381;
  for (let i = 0; i < str.length; i++) h = ((h << 5) + h + str.charCodeAt(i)) | 0;
  return (h >>> 0).toString(36);
}

// Cùng 1 nội dung chưa gửi được → giữ NGUYÊN mã (server nhận 2 lần vẫn chỉ ghi 1 lần).
// Nội dung đã sửa → mã mới.
function getSubmitId(res) {
  const sig = simpleHash(JSON.stringify(res.results || []));
  if (res.pending_submit && res.pending_submit.sig === sig) return res.pending_submit.id;
  const id = `${res.nguoi || 'x'}-${res.date || ''}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
  res.pending_submit = { id, sig };
  return id;
}

function sendErr(reason, retry) { const e = new Error(reason); e.reason = reason; e.retry = retry !== false; return e; }

async function sendOnce(payload) {
  if (typeof navigator !== 'undefined' && navigator.onLine === false) throw sendErr('Điện thoại đang không có mạng (Wi-Fi/4G tắt hoặc yếu)');
  const ctl = new AbortController();
  const timer = setTimeout(() => ctl.abort(), SEND_TIMEOUT_MS);
  let res;
  try {
    res = await fetch(SHEET_ENDPOINT, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: payload,
      signal: ctl.signal
    });
  } catch (e) {
    if (e && e.name === 'AbortError') throw sendErr(`Quá ${SEND_TIMEOUT_MS / 1000} giây không có phản hồi (mạng yếu)`);
    throw sendErr('Không kết nối được tới máy chủ (mất mạng hoặc mạng bị chặn)');
  } finally { clearTimeout(timer); }
  if (!res.ok) throw sendErr(`Máy chủ báo lỗi HTTP ${res.status}`);
  let body;
  try { body = await res.json(); }
  catch (e) { throw sendErr('Máy chủ trả về trang lạ, không phải kết quả (link gửi có thể đã đổi hoặc chưa cấp quyền)'); }
  if (!body || !body.ok) throw sendErr('Máy chủ từ chối ghi: ' + ((body && body.error) || 'không rõ lý do'));
  return body;
}

async function sendToSheet(result, onRetry) {
  const payload = JSON.stringify(result);
  let lastErr;
  for (let i = 1; i <= SEND_ATTEMPTS; i++) {
    try { return await sendOnce(payload); }
    catch (e) {
      lastErr = e;
      if (!e.retry || i === SEND_ATTEMPTS) break;
      if (onRetry) onRetry(i + 1, SEND_ATTEMPTS);
      await new Promise(r => setTimeout(r, SEND_RETRY_DELAYS_MS[i - 1] || 5000));
    }
  }
  if (lastErr) lastErr.reason = `${lastErr.reason} (đã thử ${SEND_ATTEMPTS} lần)`;
  throw lastErr;
}

function doSubmit(isEmergency) {
  const prevCount = currentResult.submit_count || 0;
  const prevAt = currentResult.submitted_at;

  isSending = true;
  setSubmitButtonState('sending');

  currentResult.submit_count = prevCount + 1;
  currentResult.submitted_at = new Date().toISOString();
  currentResult.submitted = true;
  currentResult.submit_id = getSubmitId(currentResult);
  saveResult(currentResult);

  const json = JSON.stringify(currentResult, null, 2);
  const blob = new Blob([json], { type: 'application/json' });
  const filename = `HGC_${currentResult.date}_${currentResult.nguoi}.json`;

  // Ưu tiên: gửi thẳng lên Google Sheet qua Apps Script (không cần thao tác gì)
  if (SHEET_ENDPOINT) {
    toast(isEmergency
      ? '⏳ Đang gửi khẩn cấp cho Giám sát...'
      : (currentResult.submit_count > 1
          ? `⏳ Đang gửi lại (lần ${currentResult.submit_count}/${MAX_SUBMIT_COUNT})...`
          : '⏳ Đang gửi cho Giám sát...'));
    sendToSheet(currentResult, (n, max) => toast(`⏳ Gửi chưa được — đang thử lại (lần ${n}/${max})...`))
      .then(result => {
        delete currentResult.send_error;
        delete currentResult.pending_submit;
        saveResult(currentResult);
        toast(result && result.duplicate
          ? '✅ Kết quả đã có trên hệ thống từ trước (không ghi trùng)'
          : (isEmergency ? '✅ Đã gửi khẩn cấp — Tim sẽ kiểm tra lại sau!' : '✅ Đã gửi kết quả cho Giám sát!'));
        isSending = false;
        setSubmitButtonState('idle');
      })
      .catch(err => {
        // Không tính là 1 lần gửi thật; ghi rõ "chưa gửi được" + lý do thật, giữ dữ liệu trong máy.
        const reason = (err && err.reason) || 'Lỗi không rõ';
        currentResult.submit_count = prevCount;
        currentResult.submitted_at = prevAt;
        currentResult.send_error = { reason, at: new Date().toISOString() };
        saveResult(currentResult);
        toast(`❌ CHƯA GỬI ĐƯỢC — ${reason}`);
        isSending = false;
        setSubmitButtonState('idle');
        shareOrDownload(blob, filename);
      });
    return;
  }

  // Không có endpoint → cách cũ (Web Share / tải file)
  isSending = false;
  setSubmitButtonState('idle');
  shareOrDownload(blob, filename);
}

// Web Share API (Android share sheet — gồm Zalo); không được thì tải file
function shareOrDownload(blob, filename) {
  if (navigator.share && navigator.canShare) {
    const file = new File([blob], filename, { type: 'application/json' });
    if (navigator.canShare({ files: [file] })) {
      navigator.share({
        title: `HGC Nhập liệu - ${currentResult.nguoi} - ${fmtDate(currentResult.date)}`,
        text: `Kết quả sản xuất ${currentResult.nguoi} ngày ${fmtDate(currentResult.date)}`,
        files: [file]
      }).then(() => toast('✅ Đã gửi kết quả!'))
        .catch(err => { if (err.name !== 'AbortError') downloadJSON(blob, filename); });
      return;
    }
  }
  // Fallback: download file
  downloadJSON(blob, filename);
  toast('📥 Đã lưu file — nhờ gửi Zalo cho Giám sát');
}

function downloadJSON(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = filename; a.click();
  URL.revokeObjectURL(url);
}

// ── Thêm LSX — inline card (không dùng modal) ────────────────
let inlineSt = '';

function openAddLSX() {
  // Nếu card đang mở rồi thì scroll tới và focus
  const existing = document.getElementById('add-lsx-inline');
  if (existing) { existing.scrollIntoView({behavior:'smooth',block:'center'}); return; }

  inlineSt = '';

  const card = document.createElement('div');
  card.id = 'add-lsx-inline';
  card.className = 'w-card worker-added';
  card.innerHTML = `
    <div style="font-size:13px;font-weight:700;color:#1e40af;margin-bottom:10px">
      ✏️ Lệnh mới — tự thêm
    </div>

    <!-- Ngày thực hiện (sửa được — dùng để nhập bù ngày trước) -->
    <div style="margin-bottom:8px">
      <div class="w-loc-label" style="margin-bottom:4px">📅 Ngày thực hiện <span style="color:#ef4444">*</span></div>
      <input type="date" id="ai-ngay" class="w-loc-input" style="width:100%" value="${state.date}">
      <div style="font-size:11px;color:#94a3b8;margin-top:3px">Để nhập bù ngày trước: đổi ngày ở đây</div>
    </div>

    <!-- LSX -->
    <div style="margin-bottom:8px">
      <div class="w-loc-label" style="margin-bottom:4px">Lệnh SX (LSX) <span style="color:#ef4444">*</span></div>
      <input type="text" id="ai-lsx" class="w-loc-input" style="width:100%;text-transform:uppercase"
        placeholder="C040, PM00, S030..." list="lsx-datalist" autocomplete="off"
        oninput="aiUpdateHint(this.value.toUpperCase())">
      <div style="font-size:11px;color:#94a3b8;margin-top:3px" id="ai-hint"></div>
    </div>

    <!-- Nơi cấp + Nơi nhận -->
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-bottom:8px">
      <div>
        <div class="w-loc-label" style="margin-bottom:4px">🏺 Nơi cấp</div>
        <input type="text" id="ai-cap" class="w-loc-input" style="width:100%"
          placeholder="Bỏ trống nếu không có" list="be-datalist" autocomplete="off">
      </div>
      <div>
        <div class="w-loc-label" style="margin-bottom:4px">📦 Nơi nhận <span style="color:#ef4444">*</span></div>
        <input type="text" id="ai-nhan" class="w-loc-input" style="width:100%"
          placeholder="L001" list="be-datalist" autocomplete="off">
      </div>
    </div>

    <!-- Số lô -->
    <div style="margin-bottom:8px">
      <div class="w-loc-label" style="margin-bottom:4px">📋 Số lô</div>
      <input type="text" id="ai-lo" class="w-loc-input" style="width:100%"
        placeholder="Tùy chọn" autocomplete="off">
    </div>

    <!-- Trạng thái -->
    <div class="w-loc-label" style="margin-bottom:6px">Trạng thái <span style="color:#ef4444">*</span></div>
    <div class="w-status-row" style="margin-bottom:10px">
      <button class="w-status-btn" id="ai-btn-done"    onclick="aiSelectSt('done')">✅<span class="w-status-label">Xong</span></button>
      <button class="w-status-btn" id="ai-btn-partial" onclick="aiSelectSt('partial')">⚠️<span class="w-status-label">Một phần</span></button>
      <button class="w-status-btn" id="ai-btn-skip"    onclick="aiSelectSt('skip')">❌<span class="w-status-label">Bỏ qua</span></button>
    </div>

    <!-- Lượng -->
    <div class="w-qty-row" style="margin-bottom:8px">
      <input type="number" id="ai-luong" inputmode="numeric" placeholder="0"
        style="flex:1;padding:10px;border:1.5px solid #e2e8f0;border-radius:6px;
               font-size:18px;font-weight:700;text-align:right;width:100%">
      <span class="dvt" id="ai-dvt">lít</span>
    </div>

    <!-- Ghi chú -->
    <div class="w-note" style="margin-bottom:12px">
      <input type="text" id="ai-ghichu" placeholder="Ghi chú (nếu có)"
        style="width:100%;padding:8px 10px;border:1.5px solid #e2e8f0;
               border-radius:6px;font-size:13px">
    </div>

    <!-- Buttons -->
    <div style="display:flex;gap:8px">
      <button class="btn btn-outline btn-sm" onclick="cancelAddLSX()" style="flex:1">✕ Huỷ</button>
      <button class="btn btn-primary btn-sm" onclick="submitWorkerTask()" style="flex:2">✅ Lưu lệnh này</button>
    </div>`;

  // Chèn ngay sau nút "Thêm lệnh sản xuất" (phần tử đầu tiên trong wrap)
  const wrap  = document.getElementById('worker-task-area');
  const addBtn = wrap.querySelector('button');
  if (addBtn) addBtn.insertAdjacentElement('afterend', card);
  else wrap.prepend(card);

  card.scrollIntoView({behavior:'smooth', block:'start'});
  setTimeout(() => document.getElementById('ai-lsx')?.focus(), 300);
}

function cancelAddLSX() {
  document.getElementById('add-lsx-inline')?.remove();
  inlineSt = '';
}

function aiUpdateHint(code) {
  const info = LSX_DATA[code];
  const hint = document.getElementById('ai-hint');
  if (hint) hint.textContent = info ? `${info.mo_ta} · ĐVT: ${info.dvt||'—'}` : '';
  const dvt = document.getElementById('ai-dvt');
  if (dvt && info?.dvt) dvt.textContent = info.dvt;
}

function aiSelectSt(st) {
  inlineSt = st;
  const colors = { done:'#22c55e', partial:'#f59e0b', skip:'#94a3b8' };
  const bgs    = { done:'#f0fdf4', partial:'#fffbeb', skip:'#f1f5f9' };
  ['done','partial','skip'].forEach(s => {
    const btn = document.getElementById('ai-btn-' + s);
    if (!btn) return;
    btn.style.borderColor = (s === st) ? colors[s] : '#e2e8f0';
    btn.style.background  = (s === st) ? bgs[s]    : '#fff';
  });
}

function submitWorkerTask() {
  const baseCode = normalizeProductCode(document.getElementById('ai-lsx')?.value || '');
  const cap   = (document.getElementById('ai-cap')?.value   || '').trim().toUpperCase();
  const nhan  = (document.getElementById('ai-nhan')?.value  || '').trim().toUpperCase();
  const lo    = (document.getElementById('ai-lo')?.value    || '').trim();
  const luong = parseInt(document.getElementById('ai-luong')?.value) || 0;
  const ghi   = (document.getElementById('ai-ghichu')?.value|| '').trim();
  const ngay  = (document.getElementById('ai-ngay')?.value  || '').trim();

  const lsx = resolveProductCode(baseCode, nhan);
  if (!lsx)    { toast('⚠️ Chưa nhập mã lệnh SX'); return; }
  if (!nhan)   { toast('⚠️ Chưa nhập Nơi nhận');   return; }
  if (!ngay)   { toast('⚠️ Chưa chọn ngày thực hiện'); return; }
  if (!inlineSt){ toast('⚠️ Chưa chọn trạng thái'); return; }

  const info  = LSX_DATA[lsx] || {};

  // Giai đoạn 1 (canary): cảnh báo mềm nếu mã không có trong danh sách chuẩn — không chặn
  if (STRICT_LSX_WORKERS.includes(state.workerName) && !LSX_DATA[lsx]) {
    const ok = confirm(`⚠️ Mã lệnh "${lsx}" không có trong danh sách chuẩn (703 LSX).\nBạn có chắc muốn gửi?`);
    if (!ok) return;
  }

  const newId = 'w_' + Date.now();

  // Thêm vào plan local
  if (!state.plan) state.plan = { date: state.date, tasks: [] };
  state.plan.tasks.push({
    id: newId, be_cap: cap, lsx: baseCode, mo_ta: info.mo_ta||lsx,
    dvt: info.dvt||'lít', cong: info.cong||5,
    be_nhan: nhan, luong_dk: 0, nguoi: state.workerName,
    ghi_chu: ghi, worker_added: true
  });
  savePlan(state.plan);

  // Thêm vào result
  if (!currentResult) currentResult = { date: state.date, nguoi: state.workerName, submitted: false, results: [] };
  currentResult.results.push({
    task_id: newId, be_cap: cap, lsx, mo_ta: info.mo_ta||lsx,
    dvt: info.dvt||'lít', cong: info.cong||5,
    be_nhan: nhan, luong_dk: 0, luong_tt: luong,
    so_lo: lo, status: inlineSt, ghi_chu: ghi, worker_added: true,
    ngay_th: ngay   // ngày thực hiện riêng cho lệnh này (nhập bù ngày trước)
  });
  saveResult(currentResult);

  inlineSt = '';
  const ngayMsg = (ngay !== state.date) ? ` (ngày ${ngay})` : '';
  toast('✅ Đã thêm lệnh ' + lsx + ngayMsg);

  // Re-render toàn bộ (inline card sẽ tự biến mất)
  const myTasks = state.plan?.tasks.filter(t => t.nguoi === state.workerName) || [];
  renderWorkerTasks(state.workerName, myTasks);
}

