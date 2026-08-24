/* ===== JORIS GROUP - app.js ===== */

const isLocalPage = ['localhost', '127.0.0.1', '::1'].includes(window.location.hostname);
const API_BASE = window.location.protocol === 'file:' || (isLocalPage && window.location.port !== '3000')
  ? 'http://localhost:3000'
  : '';
const pages = ['home', 'fleet', 'tracking', 'contact'];

let fleetLoaded = false;

function showPage(id) {
  pages.forEach(p => {
    document.getElementById('page-' + p).classList.remove('active');
    const nav = document.getElementById('nav-' + p);
    if (nav) nav.classList.remove('active');
  });
  document.getElementById('page-' + id).classList.add('active');
  const nav = document.getElementById('nav-' + id);
  if (nav) nav.classList.add('active');
  window.scrollTo({ top: 0, behavior: 'smooth' });

  if (id === 'fleet') loadFleet();
}

document.addEventListener('DOMContentLoaded', () => {
  document.getElementById('burger').addEventListener('click', () => {
    document.getElementById('mobile-menu').classList.toggle('hidden');
  });

  loadFleet();
});

function closeMobile() {
  document.getElementById('mobile-menu').classList.add('hidden');
}

function escapeHtml(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

function statusClass(status) {
  return status === 'Вільний' ? 'status-free' : 'status-busy';
}

function orderStatusView(status) {
  if (status === 'Доставлено') {
    return {
      statusColor: 'text-green-700 bg-green-50 border-green-200',
      icon: 'fa-circle-check',
      iconColor: 'text-green-500'
    };
  }

  if (status === 'Нова заявка') {
    return {
      statusColor: 'text-blue-700 bg-blue-50 border-blue-200',
      icon: 'fa-inbox',
      iconColor: 'text-blue-500'
    };
  }

  return {
    statusColor: 'text-yellow-600 bg-yellow-50 border-yellow-200',
    icon: 'fa-truck',
    iconColor: 'text-yellow-500'
  };
}

function riskView(level) {
  if (level === 'high') {
    return {
      textColor: 'text-amber-700',
      badge: 'text-amber-700 bg-amber-50 border-amber-200',
      icon: 'fa-circle-exclamation'
    };
  }

  if (level === 'medium') {
    return {
      textColor: 'text-blue-700',
      badge: 'text-blue-700 bg-blue-50 border-blue-200',
      icon: 'fa-clock'
    };
  }

  return {
    textColor: 'text-green-600',
    badge: 'text-green-700 bg-green-50 border-green-200',
    icon: 'fa-circle-check'
  };
}

function percentView(value) {
  return value === null || value === undefined ? '—' : `${value}%`;
}

function delayView(delayHours) {
  if (delayHours === null || delayHours === undefined) return 'Строк уточнюється';
  if (delayHours <= 0) return 'Вчасно';
  return `${delayHours} год`;
}

function toggleAnalytics(id) {
  const panel = document.getElementById(`analytics-${id}`);
  const label = document.getElementById(`analytics-toggle-${id}`);
  const icon = document.getElementById(`analytics-icon-${id}`);
  if (!panel || !label || !icon) return;

  const isHidden = panel.classList.toggle('hidden');
  label.textContent = isHidden ? 'Показати розширений розрахунок' : 'Сховати розширений розрахунок';
  icon.classList.toggle('fa-chevron-down', isHidden);
  icon.classList.toggle('fa-chevron-up', !isHidden);
}

async function apiFetch(url, options) {
  const res = await fetch(`${API_BASE}${url}`, options);
  const data = await res.json();
  if (!res.ok || data.ok === false) {
    throw new Error(data.error || 'Помилка запиту до сервера');
  }
  return data;
}

// Form: quick order
async function submitForm(e) {
  e.preventDefault();

  const form = e.target;
  const inputs = form.querySelectorAll('input, textarea');
  const name = inputs[0].value.trim();
  const phone = inputs[1].value.trim();
  const company = inputs[2].value.trim();
  const message = inputs[3].value.trim();

  const btn = form.querySelector('button[type="submit"]');
  btn.innerHTML = '<i class="fa fa-spinner fa-spin mr-2"></i>Відправлення...';
  btn.disabled = true;

  try {
    const data = await apiFetch('/api/orders', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ name, phone, company, message })
    });

    form.reset();
    const successEl = document.getElementById('form-success');
    successEl.innerHTML = `<i class="fa fa-check-circle mr-1"></i> Дякуємо! Ваш запит прийнято. Код заявки: <span class="font-semibold">${escapeHtml(data.code)}</span>`;
    successEl.classList.remove('hidden');
    setTimeout(() => successEl.classList.add('hidden'), 7000);
    fleetLoaded = false;
  } catch (error) {
    alert('Помилка: ' + error.message);
  } finally {
    btn.innerHTML = 'Відправити запит';
    btn.disabled = false;
  }
}

// Fleet dashboard
async function loadFleet() {
  const body = document.getElementById('fleet-table-body');
  const updated = document.getElementById('fleet-updated');
  if (!body) return;

  if (!fleetLoaded) {
    body.innerHTML = '<tr><td colspan="4" class="px-6 py-8 text-center text-gray-400">Завантаження даних автопарку...</td></tr>';
  }

  try {
    const data = await apiFetch('/api/fleet');
    document.getElementById('fleet-total').textContent = data.stats.total;
    document.getElementById('fleet-free').textContent = data.stats.free;
    document.getElementById('fleet-busy').textContent = data.stats.busy;
    updated.textContent = 'Оновлено з бази даних: щойно';

    body.innerHTML = data.vehicles.map(vehicle => `
      <tr class="hover:bg-gray-50 transition-colors">
        <td class="px-6 py-4 font-mono text-gray-400">${escapeHtml(vehicle.code)}</td>
        <td class="px-6 py-4">
          <p class="font-medium text-dark">${escapeHtml(vehicle.brandModel)}</p>
          <p class="text-xs text-gray-400">${escapeHtml(vehicle.driver || 'Водій не призначений')}</p>
        </td>
        <td class="px-6 py-4 text-gray-600">${escapeHtml(vehicle.plateNumber)}</td>
        <td class="px-6 py-4"><span class="${statusClass(vehicle.status)} px-3 py-1 rounded-full text-xs font-semibold">${escapeHtml(vehicle.status)}</span></td>
      </tr>
    `).join('');

    fleetLoaded = true;
  } catch (error) {
    updated.textContent = 'Помилка оновлення';
    body.innerHTML = `
      <tr>
        <td colspan="4" class="px-6 py-8 text-center text-red-500">
          Не вдалося завантажити автопарк. Переконайтеся, що src/server.js запущено.
        </td>
      </tr>`;
  }
}

// Cargo tracking and progress analytics
async function trackOrder() {
  const code = document.getElementById('track-input').value.trim().toUpperCase();
  const el = document.getElementById('track-result');

  if (!code) {
    el.innerHTML = '<p class="text-red-500 text-sm"><i class="fa fa-exclamation-circle mr-1"></i>Введіть номер замовлення.</p>';
    return;
  }

  el.innerHTML = '<div class="tracking-result bg-gray-50 border border-gray-100 rounded-xl p-6 text-gray-500 text-sm"><i class="fa fa-spinner fa-spin mr-2 text-accent"></i>Пошук замовлення в базі даних...</div>';

  try {
    const data = await apiFetch(`/api/orders/${encodeURIComponent(code)}`);
    renderOrder(data.order);
  } catch {
    el.innerHTML = `
      <div class="tracking-result bg-red-50 border border-red-200 rounded-xl p-6 text-center">
        <i class="fa fa-circle-xmark text-red-400 text-3xl mb-3"></i>
        <p class="font-semibold text-dark font-mont">Замовлення не знайдено</p>
        <p class="text-gray-500 text-sm mt-1">Перевірте номер або зверніться до менеджера</p>
      </div>`;
  }
}

function renderOrder(o) {
  const el = document.getElementById('track-result');
  const statusView = orderStatusView(o.status);
  const progress = o.progress || { percent: 0, done: 0, remaining: 0, total: 0 };
  const analytics = o.analytics || {
    fulfillmentScore: progress.percent,
    riskLevel: 'low',
    riskLabel: 'Низький ризик',
    deadline: { status: 'Не визначено', delayHours: null, expectedDate: o.eta, actualDate: null },
    load: { weightPercent: null, volumePercent: null, maxPercent: null, status: 'Не визначено' },
    formula: { progress: progress.percent, delayPenalty: 0, loadPenalty: 0, assignmentPenalty: 0 }
  };
  const risk = riskView(analytics.riskLevel);
  const deadline = analytics.deadline || {};
  const load = analytics.load || {};
  const formula = analytics.formula || {};
  const analyticsId = String(o.code || 'order').replace(/[^A-Za-z0-9_-]/g, '');

  const steps = o.steps.map((s, i) => `
    <div class="flex items-start gap-4">
      <div class="flex flex-col items-center">
        <div class="w-8 h-8 rounded-full flex items-center justify-center shrink-0 ${s.done ? 'bg-dark' : 'bg-gray-200'}">
          <i class="fa ${s.done ? 'fa-check' : 'fa-circle'} text-xs ${s.done ? 'text-accent' : 'text-gray-400'}"></i>
        </div>
        ${i < o.steps.length - 1
          ? `<div class="w-0.5 h-8 mt-1 ${o.steps[i + 1].done ? 'bg-dark' : 'bg-gray-200'}"></div>`
          : ''}
      </div>
      <div class="pb-2">
        <p class="font-medium text-sm ${s.done ? 'text-dark' : 'text-gray-400'}">${escapeHtml(s.label)}</p>
        <p class="text-xs text-gray-400">${escapeHtml(s.date)}</p>
      </div>
    </div>`).join('');

  el.innerHTML = `
    <div class="tracking-result bg-white border rounded-xl overflow-hidden shadow-sm">
      <div class="px-6 py-5 border-b border-gray-100 flex items-center justify-between flex-wrap gap-3">
        <div>
          <p class="text-xs text-gray-400 mb-1">Номер замовлення</p>
          <p class="font-bold text-dark font-mont text-lg">${escapeHtml(o.code)}</p>
        </div>
        <span class="border ${statusView.statusColor} px-4 py-1.5 rounded-full text-sm font-semibold flex items-center gap-2">
          <i class="fa ${statusView.icon} ${statusView.iconColor}"></i>${escapeHtml(o.status)}
        </span>
      </div>
      <div class="px-6 py-5 grid sm:grid-cols-2 gap-4 border-b border-gray-100 text-sm">
        <div><p class="text-gray-400 text-xs mb-1">Маршрут</p><p class="font-medium text-dark">${escapeHtml(o.from)} → ${escapeHtml(o.to)}</p></div>
        <div><p class="text-gray-400 text-xs mb-1">Очікувана доставка</p><p class="font-medium text-dark">${escapeHtml(o.eta)}</p></div>
        <div><p class="text-gray-400 text-xs mb-1">Водій</p><p class="font-medium text-dark">${escapeHtml(o.driver)}</p></div>
        <div><p class="text-gray-400 text-xs mb-1">Транспорт</p><p class="font-medium text-dark">${escapeHtml(o.truck)}</p></div>
      </div>
      <div class="px-6 py-5 border-b border-gray-100 bg-gray-50">
        <p class="text-xs text-gray-400 mb-3">Аналітичний блок: P = (N виконаних етапів / N усіх етапів) × 100%</p>
        <div class="grid grid-cols-2 md:grid-cols-4 gap-3 text-sm">
          <div class="bg-white border border-gray-100 rounded-lg p-4">
            <p class="text-gray-400 text-xs mb-1">Прогрес доставки</p>
            <p class="text-2xl font-bold text-dark font-mont">${progress.percent}%</p>
          </div>
          <div class="bg-white border border-gray-100 rounded-lg p-4">
            <p class="text-gray-400 text-xs mb-1">Виконано етапів</p>
            <p class="text-2xl font-bold text-green-600 font-mont">${progress.done}</p>
          </div>
          <div class="bg-white border border-gray-100 rounded-lg p-4">
            <p class="text-gray-400 text-xs mb-1">Залишилось етапів</p>
            <p class="text-2xl font-bold text-red-500 font-mont">${progress.remaining}</p>
          </div>
          <div class="bg-white border border-gray-100 rounded-lg p-4">
            <p class="text-gray-400 text-xs mb-1">Поточний статус</p>
            <p class="text-sm font-semibold text-dark">${escapeHtml(o.status)}</p>
          </div>
        </div>
      </div>
      <div class="px-6 py-4 border-b border-gray-100 bg-white">
        <button type="button" onclick="toggleAnalytics('${escapeHtml(analyticsId)}')" class="w-full sm:w-auto inline-flex items-center justify-center gap-2 border border-gray-200 hover:border-accent hover:text-dark text-gray-600 px-4 py-2.5 rounded-lg text-sm font-semibold transition-colors">
          <i id="analytics-icon-${escapeHtml(analyticsId)}" class="fa fa-chevron-down text-xs text-accent"></i>
          <span id="analytics-toggle-${escapeHtml(analyticsId)}">Показати розширений розрахунок</span>
        </button>
      </div>
      <div id="analytics-${escapeHtml(analyticsId)}" class="hidden px-6 py-5 border-b border-gray-100">
        <div class="flex items-center justify-between gap-3 flex-wrap mb-4">
          <p class="text-sm font-semibold text-dark font-mont">Розширений розрахунок виконання</p>
          <span class="text-xs text-gray-400">S = P - F_delay - F_load - F_assignment</span>
        </div>

        <div class="bg-dark rounded-lg overflow-hidden">
          <div class="grid lg:grid-cols-[260px_1fr]">
            <div class="p-6 bg-dark text-white">
              <p class="text-xs text-gray-400 mb-2">Підсумкова оцінка</p>
              <div class="flex items-end gap-2 mb-4">
                <p class="text-5xl font-bold font-mont leading-none">${analytics.fulfillmentScore}</p>
                <p class="text-xl text-accent font-bold mb-1">%</p>
              </div>
              <div class="w-full bg-white/10 rounded-full h-2 mb-3">
                <div class="h-2 rounded-full bg-accent" style="width:${analytics.fulfillmentScore}%"></div>
              </div>
              <p class="text-xs text-gray-400">Інтегральний показник з урахуванням етапів, строків і призначення транспорту.</p>
            </div>

            <div class="bg-white border border-gray-100 border-l-0 p-5 min-w-0">
              <div class="space-y-3">
                <div class="flex items-start gap-3 rounded-lg bg-gray-50 border border-gray-100 p-3">
                  <div class="w-9 h-9 rounded-lg bg-white border border-gray-100 flex items-center justify-center shrink-0">
                    <i class="fa ${risk.icon} ${risk.textColor}"></i>
                  </div>
                  <div class="min-w-0 flex-1">
                    <p class="text-gray-400 text-xs mb-1">Стан виконання</p>
                    <p class="font-semibold text-dark leading-snug">${escapeHtml(analytics.riskLabel)}</p>
                    <p class="text-xs text-gray-400 mt-1">${escapeHtml(deadline.status || 'Не визначено')}</p>
                  </div>
                </div>

                <div class="grid sm:grid-cols-2 gap-3">
                  <div class="rounded-lg border border-gray-100 p-3 min-w-0">
                    <p class="text-gray-400 text-xs mb-1">Строк доставки</p>
                    <p class="font-semibold leading-snug ${deadline.delayHours > 0 ? 'text-amber-700' : 'text-green-600'}">${escapeHtml(delayView(deadline.delayHours))}</p>
                    <p class="text-xs text-gray-400 mt-1">План: ${escapeHtml(deadline.expectedDate || 'Строк уточнюється')}</p>
                  </div>
                  <div class="rounded-lg border border-gray-100 p-3 min-w-0">
                    <p class="text-gray-400 text-xs mb-1">Завантаження авто</p>
                    <p class="font-semibold leading-snug ${load.maxPercent > 100 ? 'text-amber-700' : 'text-dark'}">${escapeHtml(percentView(load.maxPercent))}</p>
                    <p class="text-xs text-gray-400 mt-1">${escapeHtml(load.status || 'Не визначено')}</p>
                  </div>
                </div>
              </div>

              <div class="mt-4 pt-4 border-t border-gray-100">
                <p class="text-gray-400 text-xs mb-3">Складові формули</p>
                <div class="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs">
                  <div class="rounded-md bg-gray-50 px-3 py-2">
                    <p class="text-gray-400">P</p>
                    <p class="font-semibold text-dark">${escapeHtml(percentView(formula.progress))}</p>
                  </div>
                  <div class="rounded-md bg-gray-50 px-3 py-2">
                    <p class="text-gray-400">F_delay</p>
                    <p class="font-semibold ${formula.delayPenalty ? 'text-amber-700' : 'text-green-600'}">-${escapeHtml(formula.delayPenalty || 0)}</p>
                  </div>
                  <div class="rounded-md bg-gray-50 px-3 py-2">
                    <p class="text-gray-400">F_load</p>
                    <p class="font-semibold ${formula.loadPenalty ? 'text-amber-700' : 'text-green-600'}">-${escapeHtml(formula.loadPenalty || 0)}</p>
                  </div>
                  <div class="rounded-md bg-gray-50 px-3 py-2">
                    <p class="text-gray-400">F_assign</p>
                    <p class="font-semibold ${formula.assignmentPenalty ? 'text-amber-700' : 'text-green-600'}">-${escapeHtml(formula.assignmentPenalty || 0)}</p>
                  </div>
                </div>
              </div>

              <div class="mt-4 pt-4 border-t border-gray-100 grid sm:grid-cols-3 gap-3 text-xs text-gray-500">
                <p class="min-w-0"><span class="font-semibold text-dark">Вага:</span> ${escapeHtml(percentView(load.weightPercent))}</p>
                <p class="min-w-0"><span class="font-semibold text-dark">Об'єм:</span> ${escapeHtml(percentView(load.volumePercent))}</p>
                <p class="min-w-0"><span class="font-semibold text-dark">Факт:</span> ${escapeHtml(deadline.actualDate || 'Ще не доставлено')}</p>
              </div>
            </div>
          </div>
        </div>
      </div>
      <div class="px-6 py-5">${steps}</div>
    </div>`;
}
