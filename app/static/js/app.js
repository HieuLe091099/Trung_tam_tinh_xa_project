// App JS for Tịnh Xá Niên Liễm Manager

let appSettings = {};
let currentMilestoneType = '10';

// Initialize
document.addEventListener('DOMContentLoaded', async () => {
    await syncFromExcel(false);
    await loadSettings();
    await loadDashboardStats();
    await loadNienLiem(1);
    await loadMilestones(1);
    await loadAllSpirits(1);
    loadExcelInfo();
});

// Toast notification helper
function showToast(message, type = 'success') {
    const container = document.getElementById('toast-container');
    const toast = document.createElement('div');
    const bgClass = type === 'success' ? 'bg-emerald-600' : (type === 'error' ? 'bg-rose-600' : 'bg-amber-600');
    const icon = type === 'success' ? 'fa-circle-check' : (type === 'error' ? 'fa-circle-exclamation' : 'fa-info');

    toast.className = `${bgClass} text-white px-4 py-3 rounded-xl shadow-lg flex items-center space-x-2 text-sm toast-slide z-50`;
    toast.innerHTML = `
        <i class="fa-solid ${icon}"></i>
        <span>${message}</span>
    `;

    container.appendChild(toast);
    setTimeout(() => {
        toast.style.opacity = '0';
        toast.style.transform = 'translateY(10px)';
        toast.style.transition = 'all 0.3s';
        setTimeout(() => toast.remove(), 300);
    }, 3500);
}

// Tab Switching
function switchTab(tabId) {
    document.querySelectorAll('.tab-btn').forEach(btn => btn.classList.remove('active-tab'));
    document.querySelectorAll('.tab-view').forEach(view => view.classList.add('hidden'));

    const activeBtn = document.getElementById(`tab-${tabId}`);
    const activeView = document.getElementById(`view-${tabId}`);

    if (activeBtn) activeBtn.classList.add('active-tab');
    if (activeView) activeView.classList.remove('hidden');

    if (tabId === 'dashboard') loadDashboardStats();
    if (tabId === 'nien-liem') loadNienLiem(1);
    if (tabId === 'milestones') loadMilestones(1);
    if (tabId === 'spirits') loadAllSpirits(1);
}

// Debounce helper
function debounce(func, wait) {
    let timeout;
    return function (...args) {
        clearTimeout(timeout);
        timeout = setTimeout(() => func.apply(this, args), wait);
    };
}

function cleanPhone(phone) {
    if (!phone) return '';
    return phone.replace(/[^0-9]/g, '');
}

function formatDisplayDate(value) {
    if (!value) return '';

    const date = String(value).trim();
    const isoDate = date.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:\s|T|$)/);
    if (isoDate) {
        return `${isoDate[3].padStart(2, '0')}/${isoDate[2].padStart(2, '0')}/${isoDate[1]}`;
    }

    const localDate = date.match(/^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})(?:\s|T|$)/);
    if (localDate) {
        return `${localDate[1].padStart(2, '0')}/${localDate[2].padStart(2, '0')}/${localDate[3]}`;
    }

    return date;
}

// ----------------- SETTINGS -----------------
async function loadSettings() {
    try {
        const res = await fetch('/api/settings');
        const json = await res.json();
        if (json.success) {
            appSettings = json.data;
            const annualTemplate = appSettings.zalo_template_nien_liem || '';
            const isLegacyAnnualTemplate = annualTemplate.includes('đến kỳ đóng niên liễm năm {year}') || annualTemplate.includes('đến kỳ niên liễm năm {year}');
            if (isLegacyAnnualTemplate && !annualTemplate.includes('{storage_term_years}')) {
                appSettings.zalo_template_nien_liem = 'Kính gửi gia đình {relative_name}, Tịnh Xá xin thông báo: Hương linh {name} (Pháp danh: {dharma_name}, Vị trí: {location}, Bài vị số: {tablet_no}) có thời hạn gửi cốt {storage_term_years} năm, từ {received_year} đến {storage_end_year}. Tình trạng: {renewal_status}. Kính mời gia đình liên hệ Tịnh Xá để gia hạn. Số tiền niên liễm: {amount} đ. Xin tri ân gia đình!';
            }
            const curY = parseInt(appSettings.current_year || '2026');
            document.getElementById('header-current-year').innerText = curY;
            document.querySelectorAll('.header-year-tag').forEach(el => el.innerText = curY);

            const nlYearSelect = document.getElementById('filter-nl-year');
            if (nlYearSelect && !nlYearSelect.dataset.initialized) {
                const years = [curY, curY - 1, curY - 2, curY + 1];
                nlYearSelect.innerHTML = years
                    .map(y => `<option value="${y}" ${y === curY ? 'selected' : ''}>Năm ${y}</option>`)
                    .join('');
                nlYearSelect.dataset.initialized = 'true';
            } else if (nlYearSelect) {
                nlYearSelect.value = String(curY);
            }

            // Update milestone dynamic year badges
            document.querySelectorAll('.calc-year-10').forEach(el => el.innerText = curY - 10);
            document.querySelectorAll('.calc-year-20').forEach(el => el.innerText = curY - 20);
            document.querySelectorAll('.calc-year-30').forEach(el => el.innerText = curY - 30);
            document.querySelectorAll('.calc-year-upcoming').forEach(el => el.innerText = curY - 9);

            // Populate settings form
            for (let k in appSettings) {
                const input = document.getElementById(`set-${k}`);
                if (input) input.value = appSettings[k];
            }
        }
    } catch (e) {
        console.error('Error loading settings:', e);
    }
}

async function saveSettings(e) {
    e.preventDefault();
    const data = {
        temple_name: document.getElementById('set-temple_name').value,
        current_year: document.getElementById('set-current_year').value,
        temple_phone: document.getElementById('set-temple_phone').value,
        temple_address: document.getElementById('set-temple_address').value,
        zalo_template_nien_liem: document.getElementById('set-zalo_template_nien_liem').value,
        zalo_template_10_nam: document.getElementById('set-zalo_template_10_nam').value
    };

    try {
        const res = await fetch('/api/settings', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(data)
        });
        const json = await res.json();
        if (json.success) {
            showToast('Đã lưu cấu hình thành công!');
            await loadSettings();
            await loadDashboardStats();
        }
    } catch (e) {
        showToast('Lỗi khi lưu cài đặt', 'error');
    }
}

// ----------------- DASHBOARD -----------------
async function loadDashboardStats() {
    try {
        const res = await fetch('/api/stats');
        const data = await res.json();
        if (!data.success) return;

        document.getElementById('stat-total').innerText = data.total_spirits.toLocaleString();
        document.getElementById('stat-with-phone').innerText = data.with_phone.toLocaleString();
        document.getElementById('stat-without-phone').innerText = data.without_phone.toLocaleString();
        document.getElementById('stat-renewal-reminders').innerText = data.renewal_reminders.toLocaleString();
        document.getElementById('stat-milestones-10').innerText = data.milestones['10_years'].toLocaleString();
        document.getElementById('badge-nien-liem').innerText = data.renewal_reminders;
        document.getElementById('badge-milestones').innerText = data.milestones['10_years'];
        document.getElementById('badge-m10').innerText = data.milestones['10_years'];
        document.getElementById('badge-m20').innerText = data.milestones['20_years'];
        document.getElementById('badge-m30').innerText = data.milestones['30_years'];

        // Populate location dropdowns
        const locSelects = ['filter-nl-location', 'filter-ms-location', 'filter-all-location'];
        locSelects.forEach(id => {
            const select = document.getElementById(id);
            if (select && select.options.length <= 1) {
                data.all_locations.forEach(loc => {
                    const opt = document.createElement('option');
                    opt.value = loc;
                    opt.innerText = loc;
                    select.appendChild(opt);
                });
            }
        });

        // Location Distribution Bars
        const container = document.getElementById('location-bars');
        container.innerHTML = '';
        const maxCount = data.by_location.length > 0 ? data.by_location[0].count : 1;

        data.by_location.forEach(item => {
            const pct = Math.round((item.count / maxCount) * 100);
            const div = document.createElement('div');
            div.className = 'bg-slate-50 p-2.5 rounded-lg border border-slate-200 text-xs';
            div.innerHTML = `
                <div class="flex justify-between font-semibold text-slate-700 mb-1">
                    <span>${item.location}</span>
                    <span class="text-amber-800 font-bold">${item.count} bài vị</span>
                </div>
                <div class="w-full bg-slate-200 h-2 rounded-full overflow-hidden">
                    <div class="bg-amber-600 h-full rounded-full" style="width: ${pct}%"></div>
                </div>
            `;
            container.appendChild(div);
        });

    } catch (e) {
        console.error('Error loading dashboard stats:', e);
    }
}

// ----------------- TAB 2: NIÊN LIỄM -----------------
async function loadNienLiem(page = 1) {
    const year = document.getElementById('filter-nl-year').value;
    const month = document.getElementById('filter-nl-month').value;
    const location = document.getElementById('filter-nl-location').value;
    const status = document.getElementById('filter-nl-status').value;
    const search = document.getElementById('filter-nl-search').value;

    const tbody = document.getElementById('nien-liem-tbody');
    tbody.innerHTML = `<tr><td colspan="6" class="text-center py-8 text-slate-400"><i class="fa-solid fa-spinner fa-spin text-xl mr-2"></i> Đang tải dữ liệu...</td></tr>`;

    try {
        const url = `/api/nien-liem?year=${year}&month=${month}&location=${encodeURIComponent(location)}&status=${status}&search=${encodeURIComponent(search)}&page=${page}&limit=50`;
        const res = await fetch(url);
        const json = await res.json();

        document.getElementById('nien-liem-count-badge').innerText = `${json.total.toLocaleString()} mục`;
        document.getElementById('nien-liem-page-info').innerText = `Hiển thị ${(page - 1) * 50 + 1} - ${Math.min(page * 50, json.total)} trên tổng số ${json.total.toLocaleString()} mục`;

        renderPagination('nien-liem-pagination', page, json.total_pages, loadNienLiem);

        if (json.data.length === 0) {
            tbody.innerHTML = `<tr><td colspan="7" class="text-center py-8 text-slate-400">Không có hồ sơ cần nhắc gia hạn trong kỳ này.</td></tr>`;
            return;
        }

        tbody.innerHTML = '';
        json.data.forEach((r, idx) => {
            const stt = (page - 1) * 50 + idx + 1;
            const tr = document.createElement('tr');
            tr.className = 'hover:bg-slate-50';

            const phoneBadge = r.relative_phone ? 
                `<span class="font-mono font-bold text-slate-800">${r.relative_phone}</span>` : 
                `<span class="text-xs bg-rose-100 text-rose-700 px-1.5 py-0.5 rounded font-semibold">Chưa có SĐT</span>`;

            const dateStr = [r.death_date_lunar ? `ÂL: ${formatDisplayDate(r.death_date_lunar)}` : '', r.death_date_solar ? `DL: ${formatDisplayDate(r.death_date_solar)}` : ''].filter(Boolean).join('<br>') || '--';
            const yearsElapsed = r.years_elapsed ?? (r.received_year && r.year ? r.year - r.received_year : 0);
            const durationInfo = `
                <div class="text-[11px] font-bold text-indigo-700">${r.storage_term_years} năm lưu cốt</div>
                <div class="mt-0.5 text-[10px] font-medium text-amber-700">Đã gửi: ${yearsElapsed} năm</div>
                <div class="mt-0.5 text-[10px] font-medium text-slate-500">Từ ${r.received_year || '--'} • ${r.renewal_status}</div>
            `;

            tr.innerHTML = `
                <td class="px-4 py-3 text-center text-xs font-semibold text-slate-500">${stt}</td>
                <td class="px-4 py-3">
                    <span class="font-bold text-amber-900">${r.location_detail || '--'}</span>
                    <div class="text-xs text-slate-500">Hàng: ${r.row_position || '--'} | STT: <b>${r.tablet_no || '--'}</b></div>
                </td>
                <td class="px-4 py-3">
                    <div class="font-bold text-slate-900">${r.name}</div>
                    ${r.dharma_name ? `<div class="text-xs text-amber-700 font-medium">PD: ${r.dharma_name}</div>` : ''}
                </td>
                <td class="px-4 py-3 text-center text-xs text-slate-600">
                    <div class="font-bold text-indigo-700">${yearsElapsed} năm</div>
                    <div class="mt-1 text-[10px] text-slate-500">${r.storage_term_years} năm theo hạn</div>
                    <div class="mt-1 text-[10px] text-amber-700">${r.received_year || '--'} → ${r.storage_end_year || '--'}</div>
                </td>
                <td class="px-4 py-3 text-xs text-slate-600">${dateStr}</td>
                <td class="px-4 py-3">
                    <div class="text-xs font-medium text-slate-700">${r.relative_name || '<i class="text-slate-400">Chưa có tên</i>'}</div>
                    <div class="mt-0.5">${phoneBadge}</div>
                </td>
                <td class="px-4 py-3 text-center whitespace-nowrap space-x-1">
                    <button onclick="copyZaloNienLiem(${JSON.stringify(r).replace(/"/g, '&quot;')})" class="bg-blue-50 hover:bg-blue-100 text-blue-700 border border-blue-200 text-xs p-1.5 rounded transition" title="Copy mẫu tin nhắn Zalo/SMS">
                        <i class="fa-solid fa-copy"></i>
                    </button>
                    ${r.relative_phone ? `
                        <a href="https://zalo.me/${cleanPhone(r.relative_phone)}" target="_blank" class="inline-block bg-sky-500 hover:bg-sky-600 text-white text-xs p-1.5 rounded transition" title="Nhắn Zalo">
                            <i class="fa-solid fa-comment-dots"></i>
                        </a>
                    ` : ''}
                    <button onclick="openEditSpiritModal(${r.id})" class="bg-slate-100 hover:bg-slate-200 text-slate-600 text-xs p-1.5 rounded transition" title="Sửa thông tin">
                        <i class="fa-solid fa-pen"></i>
                    </button>
                </td>
            `;
            tbody.appendChild(tr);
        });

    } catch (e) {
        console.error('Error loading nien liem:', e);
        tbody.innerHTML = `<tr><td colspan="6" class="text-center py-8 text-rose-500">Lỗi khi tải dữ liệu. Vui lòng thử lại.</td></tr>`;
    }
}

// ----------------- TAB 3: MỐC 10 NĂM -----------------
function setMilestoneType(type) {
    currentMilestoneType = type;
    document.querySelectorAll('.m-type-btn').forEach(b => {
        b.className = 'm-type-btn bg-slate-100 hover:bg-slate-200 text-slate-700 px-4 py-2 rounded-lg text-xs font-bold transition flex items-center gap-1.5';
    });
    const active = document.getElementById(`m-btn-${type}`);
    if (active) {
        active.className = 'm-type-btn bg-indigo-600 text-white px-4 py-2 rounded-lg text-xs font-bold transition flex items-center gap-1.5 shadow-sm';
    }
    loadMilestones(1);
}

async function loadMilestones(page = 1) {
    const location = document.getElementById('filter-ms-location').value;
    const search = document.getElementById('filter-ms-search').value;
    const tbody = document.getElementById('milestones-tbody');
    tbody.innerHTML = `<tr><td colspan="9" class="text-center py-8 text-slate-400"><i class="fa-solid fa-spinner fa-spin text-xl mr-2"></i> Đang tải dữ liệu...</td></tr>`;

    try {
        const url = `/api/milestones?type=${currentMilestoneType}&location=${encodeURIComponent(location)}&search=${encodeURIComponent(search)}&page=${page}&limit=50`;
        const res = await fetch(url);
        const json = await res.json();

        document.getElementById('milestones-page-info').innerText = `Hiển thị ${(page - 1) * 50 + 1} - ${Math.min(page * 50, json.total)} trên tổng số ${json.total.toLocaleString()} mục`;
        renderPagination('milestones-pagination', page, json.total_pages, loadMilestones);

        if (json.data.length === 0) {
            tbody.innerHTML = `<tr><td colspan="9" class="text-center py-8 text-slate-400">Không có bản ghi nào ở mốc này.</td></tr>`;
            return;
        }

        tbody.innerHTML = '';
        json.data.forEach((r, idx) => {
            const stt = (page - 1) * 50 + idx + 1;
            const tr = document.createElement('tr');
            tr.className = r.has_received_date ? 'bg-indigo-50/30 hover:bg-indigo-50/60' : 'hover:bg-slate-50';

            const phoneBadge = r.relative_phone ? 
                `<span class="font-mono font-bold text-slate-800">${r.relative_phone}</span>` : 
                `<span class="text-xs bg-rose-100 text-rose-700 px-1.5 py-0.5 rounded font-semibold">Chưa có SĐT</span>`;

            const recDateBadge = r.has_received_date ?
                `<span class="inline-flex items-center px-2 py-0.5 rounded-lg text-xs font-bold bg-indigo-100 text-indigo-900 border border-indigo-200 shadow-2xs"><i class="fa-solid fa-calendar-check mr-1 text-indigo-600"></i> ${formatDisplayDate(r.received_date)}</span>` :
                `<span class="text-xs text-slate-400 italic">Chưa có (theo năm mất)</span>`;

            const remainingYears = r.effective_end_year ? r.effective_end_year - json.current_year : null;
            const expiryLabel = r.effective_end_year ?
                `<div class="text-[10px] text-rose-700 font-semibold">Hạn gửi: ${r.effective_end_year}${remainingYears > 0 ? ` (còn ${remainingYears} năm)` : remainingYears === 0 ? ' (đến hạn)' : ' (quá hạn)'}</div>` : '';
            const yearLabel = r.has_received_date ?
                `<div class="font-bold text-indigo-900">${r.effective_year || '--'}</div><span class="text-[10px] text-indigo-600 font-semibold uppercase">Năm nhận</span>${expiryLabel}` :
                `<div class="font-bold text-slate-700">${r.effective_year || '--'}</div><span class="text-[10px] text-slate-400">Năm mất/gửi</span>${expiryLabel}`;

            tr.innerHTML = `
                <td class="px-4 py-3 text-center text-xs font-semibold text-slate-500">${stt}</td>
                <td class="px-4 py-3">
                    <span class="font-bold text-slate-900">${r.location_detail || '--'}</span>
                    <div class="text-xs text-slate-500">Hàng: ${r.row_position || '--'} | STT: <b>${r.tablet_no || '--'}</b></div>
                </td>
                <td class="px-4 py-3">
                    <div class="font-bold text-slate-900">${r.name}</div>
                    ${r.dharma_name ? `<div class="text-xs text-amber-700 font-medium">PD: ${r.dharma_name}</div>` : ''}
                </td>
                <td class="px-4 py-3 text-center">${recDateBadge}</td>
                <td class="px-4 py-3 text-center">${yearLabel}</td>
                <td class="px-4 py-3 text-center">
                    <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-extrabold ${r.has_received_date ? 'bg-indigo-100 text-indigo-900 border border-indigo-300' : 'bg-slate-100 text-slate-700 border border-slate-200'}">
                        <i class="fa-solid fa-hourglass-end mr-1"></i> ${r.milestone_years} năm
                    </span>
                </td>
                <td class="px-4 py-3">
                    <div class="text-xs font-medium text-slate-700">${r.relative_name || '<i class="text-slate-400">Chưa có tên</i>'}</div>
                    <div class="mt-0.5">${phoneBadge}</div>
                </td>
                <td class="px-4 py-3 text-xs text-slate-500 max-w-xs truncate">${r.note || '--'}</td>
                <td class="px-4 py-3 text-center whitespace-nowrap space-x-1">
                    <button onclick="copyZaloMilestone(${JSON.stringify(r).replace(/"/g, '&quot;')})" class="bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200 text-xs px-2.5 py-1 rounded font-semibold transition" title="Copy mẫu tin nhắn 10 năm">
                        <i class="fa-solid fa-copy mr-1"></i> Copy TB
                    </button>
                    ${r.relative_phone ? `
                        <a href="https://zalo.me/${cleanPhone(r.relative_phone)}" target="_blank" class="inline-block bg-sky-500 hover:bg-sky-600 text-white text-xs p-1.5 rounded transition" title="Nhắn Zalo">
                            <i class="fa-solid fa-comment-dots"></i>
                        </a>
                    ` : ''}
                    <button onclick="openEditSpiritModal(${r.id})" class="bg-slate-100 hover:bg-slate-200 text-slate-600 text-xs p-1.5 rounded transition" title="Sửa thông tin">
                        <i class="fa-solid fa-pen"></i>
                    </button>
                </td>
            `;
            tbody.appendChild(tr);
        });

    } catch (e) {
        console.error('Error loading milestones:', e);
    }
}

// ----------------- TAB 4: TRA CỨU TOÀN BỘ -----------------
async function loadAllSpirits(page = 1) {
    const location = document.getElementById('filter-all-location').value;
    const search = document.getElementById('filter-all-search').value;

    const tbody = document.getElementById('all-spirits-tbody');
    tbody.innerHTML = `<tr><td colspan="8" class="text-center py-8 text-slate-400"><i class="fa-solid fa-spinner fa-spin text-xl mr-2"></i> Đang tải dữ liệu...</td></tr>`;

    try {
        const url = `/api/spirits?location=${encodeURIComponent(location)}&search=${encodeURIComponent(search)}&page=${page}&limit=50`;
        const res = await fetch(url);
        const json = await res.json();

        document.getElementById('all-spirits-page-info').innerText = `Hiển thị ${(page - 1) * 50 + 1} - ${Math.min(page * 50, json.total)} trên tổng số ${json.total.toLocaleString()} mục`;
        renderPagination('all-spirits-pagination', page, json.total_pages, loadAllSpirits);

        if (json.data.length === 0) {
            tbody.innerHTML = `<tr><td colspan="8" class="text-center py-8 text-slate-400">Không tìm thấy kết quả.</td></tr>`;
            return;
        }

        tbody.innerHTML = '';
        json.data.forEach(r => {
            const tr = document.createElement('tr');
            tr.className = 'hover:bg-slate-50';

            const phoneBadge = r.relative_phone ? 
                `<span class="font-mono font-bold text-slate-800">${r.relative_phone}</span>` : 
                `<span class="text-xs bg-rose-100 text-rose-700 px-1.5 py-0.5 rounded font-semibold">Chưa có SĐT</span>`;

            const dateStr = [r.death_date_lunar ? `ÂL: ${formatDisplayDate(r.death_date_lunar)}` : '', r.death_date_solar ? `DL: ${formatDisplayDate(r.death_date_solar)}` : ''].filter(Boolean).join(' | ') || '--';
            const recBadge = r.received_date ? `<div class="mt-0.5 text-[11px] font-bold text-indigo-800"><i class="fa-solid fa-calendar-check mr-1 text-indigo-600"></i>Nhận: ${formatDisplayDate(r.received_date)}</div>` : '';

            tr.innerHTML = `
                <td class="px-4 py-3 text-center text-xs font-mono text-slate-400">${r.id}</td>
                <td class="px-4 py-3">
                    <span class="font-bold text-amber-900">${r.location_detail || '--'}</span>
                    <div class="text-xs text-slate-500">Hàng: ${r.row_position || '--'} | STT: <b>${r.tablet_no || '--'}</b></div>
                </td>
                <td class="px-4 py-3 font-bold text-slate-900">${r.name}</td>
                <td class="px-4 py-3 text-amber-700 text-xs font-semibold">${r.dharma_name || '--'}</td>
                <td class="px-4 py-3 text-xs text-slate-600">
                    <div>${dateStr}</div>
                    ${recBadge}
                </td>
                <td class="px-4 py-3">
                    <div class="text-xs font-medium text-slate-700">${r.relative_name || '<i class="text-slate-400">Chưa có tên</i>'}</div>
                    <div class="mt-0.5">${phoneBadge}</div>
                </td>
                <td class="px-4 py-3 text-xs text-slate-500 max-w-xs truncate">${r.relative_address || r.note || '--'}</td>
                <td class="px-4 py-3 text-center space-x-1 whitespace-nowrap">
                    <button onclick="openEditSpiritModal(${r.id})" class="bg-amber-100 hover:bg-amber-200 text-amber-900 text-xs px-2.5 py-1 rounded font-semibold transition">
                        <i class="fa-solid fa-pen mr-1"></i> Sửa
                    </button>
                    <button onclick="deleteSpirit(${r.id}, '${String(r.name || 'Hương linh').replace(/'/g, "\\'")}')" class="bg-rose-100 hover:bg-rose-200 text-rose-700 text-xs px-2.5 py-1 rounded font-semibold transition">
                        <i class="fa-solid fa-trash mr-1"></i> Xóa
                    </button>
                </td>
            `;
            tbody.appendChild(tr);
        });

    } catch (e) {
        console.error('Error loading all spirits:', e);
    }
}

// ----------------- COPY MESSAGES -----------------
function copyZaloNienLiem(r) {
    let tpl = appSettings.zalo_template_nien_liem || '';
    tpl = tpl.replace('{relative_name}', r.relative_name || 'Quý Thân Nhân')
             .replace('{name}', r.name || '')
             .replace('{dharma_name}', r.dharma_name || '---')
             .replace('{location}', r.location_detail || '')
             .replace('{row_position}', r.row_position || '')
             .replace('{tablet_no}', r.tablet_no || '')
             .replace('{year}', r.year || appSettings.current_year || '2026')
             .replace('{received_date}', formatDisplayDate(r.received_date) || '---')
             .replace('{received_year}', r.received_year || '---')
             .replace('{storage_term_years}', r.storage_term_years ?? '---')
             .replace('{storage_end_year}', r.storage_end_year || '---')
             .replace('{renewal_status}', r.renewal_status || '');
    tpl = tpl.replace('{amount}', Number(appSettings.annual_fee || 0).toLocaleString('vi-VN'));

    navigator.clipboard.writeText(tpl).then(() => {
        showToast(`Đã copy mẫu tin nhắn Niên Liễm cho ${r.name}! Dán vào Zalo/SMS để gửi.`);
    });
}

function copyZaloMilestone(r) {
    let tpl = appSettings.zalo_template_10_nam || '';
    const curYear = appSettings.current_year || '2026';
    const startYear = r.effective_year || r.received_year || r.extracted_year || '---';
    const milestoneYears = r.milestone_years || (curYear - (r.effective_year || startYear));
    const recDateText = r.received_date ? ` (Ngày nhận cốt: ${formatDisplayDate(r.received_date)})` : '';

    tpl = tpl.replace('{relative_name}', r.relative_name || 'Quý Thân Nhân')
             .replace('{name}', r.name || '')
             .replace('{dharma_name}', r.dharma_name || '---')
             .replace('{location}', r.location_detail || '')
             .replace('{tablet_no}', r.tablet_no || '')
             .replace('{years_milestone}', milestoneYears)
             .replace('{start_year}', startYear)
             .replace('{received_date}', r.received_date || startYear)
             .replace('{current_year}', curYear);

    navigator.clipboard.writeText(tpl).then(() => {
        showToast(`Đã copy mẫu thông báo mốc ${milestoneYears} năm cho ${r.name}!`);
    });
}

// ----------------- MODALS -----------------
function openModal(id) {
    document.getElementById(id).classList.remove('hidden');
}

function closeModal(id) {
    document.getElementById(id).classList.add('hidden');
}

// ----------------- EDIT SPIRIT MODAL -----------------
async function deleteSpirit(spiritId, spiritName) {
    const confirmed = window.confirm(`Bạn có chắc muốn xóa hương linh "${spiritName}" khỏi cơ sở dữ liệu?\nHành động này sẽ xóa cả dữ liệu liên quan và không thể hoàn tác.`);
    if (!confirmed) return;

    try {
        const res = await fetch(`/api/spirit/${spiritId}`, { method: 'DELETE' });
        const json = await res.json();

        if (!res.ok || !json.success) {
            throw new Error(json.message || 'Xóa hương linh thất bại');
        }

        const syncFailed = json.excel_sync && !json.excel_sync.success;
        const syncMessage = json.excel_sync ? ` ${json.excel_sync.message}` : '';
        showToast((json.message || 'Đã xóa hương linh khỏi cơ sở dữ liệu') + syncMessage, syncFailed ? 'error' : 'success');
        if (!syncFailed) loadExcelInfo();
        await loadAllSpirits(1);
    } catch (error) {
        console.error('Error deleting spirit:', error);
        showToast(error.message || 'Lỗi khi xóa hương linh', 'error');
    }
}

async function openEditSpiritModal(spiritId) {
    try {
        const res = await fetch(`/api/spirit/${spiritId}`);
        const json = await res.json();
        if (!json.success) return;

        const s = json.data;
        document.getElementById('edit-spirit_id').value = s.id;
        document.getElementById('edit-name').value = s.name || '';
        document.getElementById('edit-dharma_name').value = s.dharma_name || '';
        document.getElementById('edit-location_detail').value = s.location_detail || '';
        document.getElementById('edit-row_position').value = s.row_position || '';
        document.getElementById('edit-tablet_no').value = s.tablet_no || '';
        document.getElementById('edit-death_date_lunar').value = s.death_date_lunar || '';
        document.getElementById('edit-death_date_solar').value = s.death_date_solar || '';
        document.getElementById('edit-received_date').value = s.received_date || '';
        document.getElementById('edit-storage_end_year').value = s.storage_end_year || '';
        document.getElementById('edit-extracted_year').value = s.extracted_year || '';
        document.getElementById('edit-extracted_month').value = s.extracted_month || '';
        document.getElementById('edit-relative_name').value = s.relative_name || '';
        document.getElementById('edit-relative_phone').value = s.relative_phone || '';
        document.getElementById('edit-relative_address').value = s.relative_address || '';
        document.getElementById('edit-note').value = s.note || '';

        document.getElementById('edit-modal-title').innerText = `Cập Nhật: ${s.name} (ID: ${s.id})`;
        openModal('edit-spirit-modal');
    } catch (e) {
        showToast('Lỗi khi tải thông tin bài vị', 'error');
    }
}

function openAddNewModal() {
    document.getElementById('edit-spirit_id').value = '';
    document.getElementById('edit-spirit-form').reset();
    document.getElementById('edit-received_date').value = '';
    document.getElementById('edit-storage_end_year').value = '';
    document.getElementById('edit-modal-title').innerText = 'Thêm Bài Vị / Hương Linh Mới';
    openModal('edit-spirit-modal');
}

async function submitEditSpirit(e) {
    e.preventDefault();
    const id = document.getElementById('edit-spirit_id').value;
    const data = {
        name: document.getElementById('edit-name').value,
        dharma_name: document.getElementById('edit-dharma_name').value,
        location_detail: document.getElementById('edit-location_detail').value,
        row_position: document.getElementById('edit-row_position').value,
        tablet_no: document.getElementById('edit-tablet_no').value,
        death_date_lunar: document.getElementById('edit-death_date_lunar').value,
        death_date_solar: document.getElementById('edit-death_date_solar').value,
        received_date: document.getElementById('edit-received_date').value,
        storage_end_year: document.getElementById('edit-storage_end_year').value ? parseInt(document.getElementById('edit-storage_end_year').value) : null,
        extracted_year: document.getElementById('edit-extracted_year').value ? parseInt(document.getElementById('edit-extracted_year').value) : null,
        extracted_month: document.getElementById('edit-extracted_month').value ? parseInt(document.getElementById('edit-extracted_month').value) : null,
        relative_name: document.getElementById('edit-relative_name').value,
        relative_phone: document.getElementById('edit-relative_phone').value,
        relative_address: document.getElementById('edit-relative_address').value,
        note: document.getElementById('edit-note').value
    };

    try {
        const url = id ? `/api/spirit/${id}` : `/api/spirit`;
        const res = await fetch(url, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(data)
        });
        const json = await res.json();
        if (json.success) {
            closeModal('edit-spirit-modal');
            const syncFailed = json.excel_sync && !json.excel_sync.success;
            const syncMessage = json.excel_sync ? ` ${json.excel_sync.message}` : '';
            showToast((json.message || 'Lưu thành công') + syncMessage, syncFailed ? 'error' : 'success');
            if (!syncFailed) loadExcelInfo();
            await loadDashboardStats();
            await loadNienLiem(1);
            await loadMilestones(1);
            await loadAllSpirits(1);
        }
    } catch (e) {
        showToast('Lỗi khi lưu dữ liệu', 'error');
    }
}

// ----------------- EXPORT EXCEL -----------------
function exportNienLiemExcel() {
    const year = document.getElementById('filter-nl-year').value;
    const month = document.getElementById('filter-nl-month').value;
    const location = document.getElementById('filter-nl-location').value;
    const status = document.getElementById('filter-nl-status').value;
    const search = document.getElementById('filter-nl-search').value;

    const url = `/api/export/nien-liem?year=${year}&month=${month}&location=${encodeURIComponent(location)}&status=${status}&search=${encodeURIComponent(search)}`;
    window.location.href = url;
}

function exportMilestonesExcel() {
    const location = document.getElementById('filter-ms-location').value;
    const source = document.getElementById('filter-ms-source')?.value || 'all';
    const url = `/api/export/milestones?type=${currentMilestoneType}&location=${encodeURIComponent(location)}&source=${source}`;
    window.location.href = url;
}

// ----------------- SHORTCUTS -----------------
function goToNienLiemRenewals() {
    switchTab('nien-liem');
    document.getElementById('filter-nl-year').value = appSettings.current_year || '2026';
    document.getElementById('filter-nl-month').value = '';
    loadNienLiem(1);
}

function goToMilestones10() {
    switchTab('milestones');
    setMilestoneType('10');
}

function refreshData() {
    loadSettings();
    loadDashboardStats();
    loadNienLiem(1);
    loadMilestones(1);
    loadAllSpirits(1);
    showToast('Đã làm mới toàn bộ dữ liệu!');
}

// ----------------- SYNC EXCEL -----------------
async function loadExcelInfo() {
    try {
        const res = await fetch('/api/excel-info');
        const json = await res.json();
        const fnEl = document.getElementById('excel-info-filename');
        const mtEl = document.getElementById('excel-info-mtime');
        if (!fnEl) return;
        if (json.success && json.exists) {
            fnEl.innerText = json.file_name;
            mtEl.innerText = json.modified_time;
        } else {
            fnEl.innerText = 'Không tìm thấy file Excel!';
            fnEl.className = 'font-mono font-bold text-rose-600 ml-1';
            if (mtEl) mtEl.innerText = '--';
        }
    } catch (e) {
        console.error('Lỗi kiểm tra file Excel:', e);
    }
}

async function syncFromExcel(refresh = true) {
    const btns = ['btn-sync-excel-header', 'btn-sync-excel-settings'].map(id => document.getElementById(id));
    btns.forEach(btn => {
        if (btn) {
            btn.disabled = true;
            btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> <span class="hidden sm:inline">Đang đồng bộ...</span>';
        }
    });

    try {
        const res = await fetch('/api/sync-excel', { method: 'POST' });
        const json = await res.json();

        if (json.success) {
            showToast('✅ ' + json.message);
            if (refresh) {
                await loadDashboardStats();
                await loadNienLiem(1);
                await loadMilestones(1);
                await loadAllSpirits(1);
            }
            loadExcelInfo();
        } else {
            showToast('❌ ' + (json.message || 'Đồng bộ thất bại!'), 'error');
        }
    } catch (e) {
        showToast('❌ Lỗi kết nối khi đồng bộ Excel: ' + e.message, 'error');
    } finally {
        btns.forEach(btn => {
            if (btn) {
                btn.disabled = false;
                const isHeader = btn.id === 'btn-sync-excel-header';
                btn.innerHTML = isHeader
                    ? '<i class="fa-solid fa-file-excel text-amber-300"></i><span class="hidden sm:inline">Đồng Bộ Excel</span>'
                    : '<i class="fa-solid fa-arrows-rotate"></i><span>Đồng Bộ Ngay Từ Excel</span>';
            }
        });
    }
}

async function syncToExcel() {
    // Xác nhận trước khi ghi đè file Excel
    const confirmed = confirm(
        '⚠️ Ghi Ngược Ra File Excel Gốc\n\n' +
        'Thao tác này sẽ cập nhật dữ liệu từ hệ thống vào file Excel gốc.\n' +
        'File Excel sẽ được backup tự động vào thư mục backup_excel/ trước khi ghi.\n\n' +
        '👉 Lưu ý: Vui lòng đóng file Excel trước khi thực hiện!\n\n' +
        'Bạn có muốn tiếp tục không?'
    );
    if (!confirmed) return;

    const btns = ['btn-export-excel-header', 'btn-export-excel-settings'].map(id => document.getElementById(id));
    const originalHtml = {};
    btns.forEach(btn => {
        if (btn) {
            originalHtml[btn.id] = btn.innerHTML;
            btn.disabled = true;
            btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> <span class="hidden sm:inline">Đang ghi ra Excel...</span>';
        }
    });

    try {
        const res = await fetch('/api/export-to-excel', { method: 'POST' });
        const json = await res.json();

        if (json.success) {
            showToast('✅ ' + json.message);
            loadExcelInfo(); // Cập nhật thời gian file thay đổi
        } else {
            // Lỗi 409 = file đang bị lock (đang mở bởi Excel)
            const isLock = res.status === 409;
            showToast(
                (isLock ? '🔒 ' : '❌ ') + (json.message || 'Ghi ra Excel thất bại!'),
                'error'
            );
        }
    } catch (e) {
        showToast('❌ Lỗi kết nối khi ghi ra Excel: ' + e.message, 'error');
    } finally {
        btns.forEach(btn => {
            if (btn) {
                btn.disabled = false;
                btn.innerHTML = originalHtml[btn.id] || btn.innerHTML;
            }
        });
    }
}


// ----------------- PAGINATION RENDERER -----------------
function renderPagination(containerId, currentPage, totalPages, callback) {
    const container = document.getElementById(containerId);
    if (!container) return;
    container.innerHTML = '';

    if (totalPages <= 1) return;

    const prevBtn = document.createElement('button');
    prevBtn.className = `px-2 py-1 rounded border border-slate-200 text-xs font-semibold ${currentPage === 1 ? 'opacity-40 cursor-not-allowed' : 'hover:bg-slate-100 text-slate-700'}`;
    prevBtn.innerHTML = `<i class="fa-solid fa-angle-left"></i>`;
    prevBtn.disabled = currentPage === 1;
    prevBtn.onclick = () => callback(currentPage - 1);
    container.appendChild(prevBtn);

    let start = Math.max(1, currentPage - 2);
    let end = Math.min(totalPages, currentPage + 2);

    for (let i = start; i <= end; i++) {
        const btn = document.createElement('button');
        btn.className = `px-2.5 py-1 rounded border text-xs font-semibold ${i === currentPage ? 'bg-amber-600 text-white border-amber-600' : 'border-slate-200 hover:bg-slate-100 text-slate-700'}`;
        btn.innerText = i;
        btn.onclick = () => callback(i);
        container.appendChild(btn);
    }

    const nextBtn = document.createElement('button');
    nextBtn.className = `px-2 py-1 rounded border border-slate-200 text-xs font-semibold ${currentPage === totalPages ? 'opacity-40 cursor-not-allowed' : 'hover:bg-slate-100 text-slate-700'}`;
    nextBtn.innerHTML = `<i class="fa-solid fa-angle-right"></i>`;
    nextBtn.disabled = currentPage === totalPages;
    nextBtn.onclick = () => callback(currentPage + 1);
    container.appendChild(nextBtn);
}

function escapeHtml(str) {
    if (!str) return '';
    return str.replace(/'/g, "\\'").replace(/"/g, '&quot;');
}

