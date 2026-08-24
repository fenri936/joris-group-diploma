// ===== JORIS GROUP - API server with SQLite =====
// Start: node src/server.js
// API: http://localhost:3000

const http = require('http');
const { DatabaseSync } = require('node:sqlite');
const fs = require('fs');
const path = require('path');

const PORT = process.env.PORT || 3000;
const ROOT_DIR = path.resolve(__dirname, '..');
const PUBLIC_DIR = path.join(ROOT_DIR, 'public');
const DB_FILE = path.join(ROOT_DIR, 'data', 'joris-group.sqlite');
const db = new DatabaseSync(DB_FILE);

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon'
};

db.exec('PRAGMA foreign_keys = ON');

function json(res, status, payload) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' });
  res.end(JSON.stringify(payload));
}

function pad(n) {
  return String(n).padStart(2, '0');
}

function currentDateTime() {
  const now = new Date();
  return `${pad(now.getDate())}.${pad(now.getMonth() + 1)}.${now.getFullYear()} ` +
    `${pad(now.getHours())}:${pad(now.getMinutes())}`;
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    let body = '';
    req.on('data', chunk => {
      body += chunk;
      if (body.length > 1_000_000) {
        req.destroy();
        reject(new Error('Request body is too large'));
      }
    });
    req.on('end', () => resolve(body));
    req.on('error', reject);
  });
}

function serveStatic(req, res, url) {
  let pathname = url.pathname === '/' ? '/index.html' : url.pathname;

  try {
    pathname = decodeURIComponent(pathname);
  } catch {
    return false;
  }

  const filePath = path.normalize(path.join(PUBLIC_DIR, pathname));
  if (!filePath.startsWith(PUBLIC_DIR + path.sep)) return false;
  if (!fs.existsSync(filePath) || !fs.statSync(filePath).isFile()) return false;

  res.writeHead(200, {
    'Content-Type': MIME_TYPES[path.extname(filePath).toLowerCase()] || 'application/octet-stream'
  });

  if (req.method === 'HEAD') {
    res.end();
    return true;
  }

  res.end(fs.readFileSync(filePath));
  return true;
}

function initDb() {
  db.exec(`
    CREATE TABLE IF NOT EXISTS "Клієнти" (
      "Код_Клієнта" INTEGER PRIMARY KEY AUTOINCREMENT,
      "ПІБ" TEXT NOT NULL,
      "Назва_Компанії" TEXT,
      "Телефон" TEXT NOT NULL,
      "Адреса" TEXT,
      "Email" TEXT
    );

    CREATE TABLE IF NOT EXISTS "Співробітники" (
      "Код_Співробітника" INTEGER PRIMARY KEY AUTOINCREMENT,
      "ПІБ" TEXT NOT NULL,
      "Посада" TEXT NOT NULL,
      "Дата_Прийняття" TEXT
    );

    CREATE TABLE IF NOT EXISTS "Автомобілі" (
      "Код_Авто" INTEGER PRIMARY KEY AUTOINCREMENT,
      "Внутрішній_Номер" TEXT NOT NULL UNIQUE,
      "Держ_Номер" TEXT NOT NULL,
      "Марка_Модель" TEXT NOT NULL,
      "Код_Водія" INTEGER,
      "Тип_Пального" TEXT,
      "Статус" TEXT NOT NULL CHECK("Статус" IN ('Вільний', 'Зайнятий')),
      FOREIGN KEY ("Код_Водія") REFERENCES "Співробітники"("Код_Співробітника")
    );

    CREATE TABLE IF NOT EXISTS "Товари" (
      "Код_Товару" INTEGER PRIMARY KEY AUTOINCREMENT,
      "Назва_Товару" TEXT NOT NULL,
      "Категорія" TEXT,
      "Од_Виміру" TEXT,
      "Ціна_Закупівлі" REAL DEFAULT 0,
      "Ціна_Продажу" REAL DEFAULT 0,
      "Наявність" INTEGER DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS "Постачальники" (
      "Код_Постачальника" INTEGER PRIMARY KEY AUTOINCREMENT,
      "Назва_Постачальника" TEXT NOT NULL,
      "Контактна_Особа" TEXT,
      "Телефон" TEXT
    );

    CREATE TABLE IF NOT EXISTS "Поставки" (
      "Код_Поставки" INTEGER PRIMARY KEY AUTOINCREMENT,
      "Дата_Поставки" TEXT NOT NULL,
      "Код_Постачальника" INTEGER NOT NULL,
      "Код_Товару" INTEGER NOT NULL,
      "Кількість_Отримано" INTEGER NOT NULL,
      "Вартість_Партії" REAL NOT NULL,
      FOREIGN KEY ("Код_Постачальника") REFERENCES "Постачальники"("Код_Постачальника"),
      FOREIGN KEY ("Код_Товару") REFERENCES "Товари"("Код_Товару")
    );

    CREATE TABLE IF NOT EXISTS "Замовлення" (
      "Код_Замовлення" INTEGER PRIMARY KEY AUTOINCREMENT,
      "Номер_Замовлення" TEXT NOT NULL UNIQUE,
      "Дата_Замовлення" TEXT NOT NULL,
      "Код_Клієнта" INTEGER,
      "Код_Співробітника" INTEGER,
      "Код_Авто" INTEGER,
      "Місто_Відправлення" TEXT,
      "Місто_Призначення" TEXT,
      "Очікувана_Доставка" TEXT,
      "Текст_Потреби" TEXT,
      "Статус" TEXT NOT NULL,
      FOREIGN KEY ("Код_Клієнта") REFERENCES "Клієнти"("Код_Клієнта"),
      FOREIGN KEY ("Код_Співробітника") REFERENCES "Співробітники"("Код_Співробітника"),
      FOREIGN KEY ("Код_Авто") REFERENCES "Автомобілі"("Код_Авто")
    );

    CREATE TABLE IF NOT EXISTS "Деталі_Замовлення" (
      "Код_Запису" INTEGER PRIMARY KEY AUTOINCREMENT,
      "Код_Замовлення" INTEGER NOT NULL,
      "Код_Товару" INTEGER NOT NULL,
      "Кількість" INTEGER NOT NULL,
      "Сума_Рядка" REAL NOT NULL,
      FOREIGN KEY ("Код_Замовлення") REFERENCES "Замовлення"("Код_Замовлення") ON DELETE CASCADE,
      FOREIGN KEY ("Код_Товару") REFERENCES "Товари"("Код_Товару")
    );

    CREATE TABLE IF NOT EXISTS "Етапи_Доставки" (
      "Код_Етапу" INTEGER PRIMARY KEY AUTOINCREMENT,
      "Код_Замовлення" INTEGER NOT NULL,
      "Порядок_Етапу" INTEGER NOT NULL,
      "Назва_Етапу" TEXT NOT NULL,
      "Виконано" INTEGER NOT NULL DEFAULT 0 CHECK("Виконано" IN (0, 1)),
      "Дата_Етапу" TEXT,
      FOREIGN KEY ("Код_Замовлення") REFERENCES "Замовлення"("Код_Замовлення") ON DELETE CASCADE
    );
  `);

  const seeded = db.prepare('SELECT COUNT(*) AS count FROM "Автомобілі"').get().count;
  if (seeded > 0) return;

  seedDb();
}

function seedDb() {
  db.exec('BEGIN');
  try {
    const addClient = db.prepare(`
      INSERT INTO "Клієнти" ("ПІБ", "Назва_Компанії", "Телефон", "Адреса", "Email")
      VALUES (?, ?, ?, ?, ?)
    `);
    addClient.run('Іваненко Іван Іванович', 'ТОВ "ПромПостач"', '+38 (067) 111-22-33', 'м. Київ', 'client1@example.com');
    addClient.run('Сидоренко Марина Олегівна', 'ТОВ "БудСервіс"', '+38 (050) 222-33-44', 'м. Харків', 'client2@example.com');

    const addEmployee = db.prepare(`
      INSERT INTO "Співробітники" ("ПІБ", "Посада", "Дата_Прийняття")
      VALUES (?, ?, ?)
    `);
    addEmployee.run('Петренко О. В.', 'Водій-експедитор', '12.02.2022');
    addEmployee.run('Коваленко М. С.', 'Водій-експедитор', '04.09.2021');
    addEmployee.run('Мельник А. П.', 'Логіст', '18.01.2023');

    const addVehicle = db.prepare(`
      INSERT INTO "Автомобілі" ("Внутрішній_Номер", "Держ_Номер", "Марка_Модель", "Код_Водія", "Тип_Пального", "Статус")
      VALUES (?, ?, ?, ?, ?, ?)
    `);
    addVehicle.run('TRK-001', 'AA 1234 BB', 'Mercedes-Benz Actros', 1, 'Дизель', 'Вільний');
    addVehicle.run('TRK-002', 'AA 5678 CC', 'MAN TGX 18.500', 2, 'Дизель', 'Зайнятий');
    addVehicle.run('TRK-003', 'AK 9012 DD', 'Volvo FH16', 1, 'Дизель', 'Вільний');
    addVehicle.run('TRK-004', 'AH 3456 EE', 'DAF XF 480', 2, 'Дизель', 'Зайнятий');
    addVehicle.run('TRK-005', 'AM 7890 FF', 'Scania R500', 1, 'Дизель', 'Вільний');
    addVehicle.run('TRK-006', 'AE 1020 KK', 'Renault Trucks T', null, 'Дизель', 'Вільний');
    addVehicle.run('TRK-007', 'BC 4455 HA', 'Iveco S-Way', null, 'Дизель', 'Вільний');
    addVehicle.run('TRK-008', 'AX 7788 IK', 'Ford Cargo', 2, 'Дизель', 'Зайнятий');

    const addProduct = db.prepare(`
      INSERT INTO "Товари" ("Назва_Товару", "Категорія", "Од_Виміру", "Ціна_Закупівлі", "Ціна_Продажу", "Наявність")
      VALUES (?, ?, ?, ?, ?, ?)
    `);
    addProduct.run('Дизельне пальне', 'Паливо', 'л', 48.20, 52.90, 12000);
    addProduct.run('Моторна олива 10W-40', 'Автотовари', 'л', 135.00, 168.00, 240);

    const addSupplier = db.prepare(`
      INSERT INTO "Постачальники" ("Назва_Постачальника", "Контактна_Особа", "Телефон")
      VALUES (?, ?, ?)
    `);
    addSupplier.run('ТОВ "НафтоПостач"', 'Гнатюк І. Р.', '+38 (044) 111-10-10');
    addSupplier.run('ТОВ "АвтоДеталь"', 'Романюк С. В.', '+38 (056) 222-20-20');

    const addSupply = db.prepare(`
      INSERT INTO "Поставки" ("Дата_Поставки", "Код_Постачальника", "Код_Товару", "Кількість_Отримано", "Вартість_Партії")
      VALUES (?, ?, ?, ?, ?)
    `);
    addSupply.run('20.04.2026', 1, 1, 8000, 385600);
    addSupply.run('22.04.2026', 2, 2, 120, 16200);

    const addOrder = db.prepare(`
      INSERT INTO "Замовлення"
        ("Номер_Замовлення", "Дата_Замовлення", "Код_Клієнта", "Код_Співробітника", "Код_Авто", "Місто_Відправлення", "Місто_Призначення", "Очікувана_Доставка", "Текст_Потреби", "Статус")
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);
    addOrder.run('ORD-001', '25.04.2026', 1, 3, 1, 'Київ', 'Дніпро', '28.04.2026, ~18:00', 'Доставка партії палива', 'В дорозі');
    addOrder.run('ORD-002', '22.04.2026', 2, 3, 2, 'Харків', 'Одеса', '26.04.2026, 14:30', 'Поставка автотоварів', 'Доставлено');

    const addItem = db.prepare(`
      INSERT INTO "Деталі_Замовлення" ("Код_Замовлення", "Код_Товару", "Кількість", "Сума_Рядка")
      VALUES (?, ?, ?, ?)
    `);
    addItem.run(1, 1, 3000, 158700);
    addItem.run(2, 2, 80, 13440);

    const addStep = db.prepare(`
      INSERT INTO "Етапи_Доставки" ("Код_Замовлення", "Порядок_Етапу", "Назва_Етапу", "Виконано", "Дата_Етапу")
      VALUES (?, ?, ?, ?, ?)
    `);
    addStep.run(1, 1, 'Замовлення прийнято', 1, '25.04.2026');
    addStep.run(1, 2, 'Вантаж завантажено', 1, '26.04.2026');
    addStep.run(1, 3, 'В дорозі', 1, '27.04.2026');
    addStep.run(1, 4, 'Доставлено', 0, null);
    addStep.run(2, 1, 'Замовлення прийнято', 1, '22.04.2026');
    addStep.run(2, 2, 'Вантаж завантажено', 1, '23.04.2026');
    addStep.run(2, 3, 'В дорозі', 1, '24.04.2026');
    addStep.run(2, 4, 'Доставлено', 1, '26.04.2026');

    db.exec('COMMIT');
  } catch (error) {
    db.exec('ROLLBACK');
    throw error;
  }
}

function calculateProgress(orderId) {
  const row = db.prepare(`
    SELECT
      COUNT(*) AS total,
      SUM(CASE WHEN "Виконано" = 1 THEN 1 ELSE 0 END) AS done
    FROM "Етапи_Доставки"
    WHERE "Код_Замовлення" = ?
  `).get(orderId);

  const total = Number(row.total || 0);
  const done = Number(row.done || 0);
  const remaining = Math.max(total - done, 0);
  const percent = total === 0 ? 0 : Math.round((done / total) * 100);

  return { total, done, remaining, percent };
}

function parseDateTime(value) {
  const text = String(value || '').trim();
  const match = text.match(/(\d{2})\.(\d{2})\.(\d{4})(?:[,\s]+(?:~)?(\d{1,2}):(\d{2}))?/);
  if (!match) return null;

  const [, day, month, year, hour = '23', minute = '59'] = match;
  const date = new Date(
    Number(year),
    Number(month) - 1,
    Number(day),
    Number(hour),
    Number(minute)
  );

  return Number.isNaN(date.getTime()) ? null : date;
}

function formatDelayHours(hours) {
  if (hours === null) return null;
  return Math.round(hours * 10) / 10;
}

function clamp(value, min, max) {
  return Math.max(min, Math.min(max, value));
}

function round1(value) {
  return Math.round(value * 10) / 10;
}

function calculateOrderAnalytics(order, progress) {
  const expectedDate = parseDateTime(order.eta);
  const actualDate = parseDateTime(order.actualDelivered);
  const checkDate = actualDate || new Date();
  const hasAssignment = Boolean(order.truckModel);

  let delayHours = null;
  let deadlineStatus = 'Не визначено';
  if (expectedDate) {
    delayHours = (checkDate.getTime() - expectedDate.getTime()) / (1000 * 60 * 60);
    if (delayHours <= 0) {
      deadlineStatus = 'Вчасно';
    } else if (delayHours <= 24 && order.status !== 'Доставлено') {
      deadlineStatus = 'Є ризик';
    } else {
      deadlineStatus = 'Прострочено';
    }
  }

  const weightKg = Number(order.totalWeightKg || 0);
  const volumeM3 = Number(order.totalVolumeM3 || 0);
  const capacityKg = Number(order.capacityTons || 0) * 1000;
  const bodyVolumeM3 = Number(order.bodyVolumeM3 || 0);
  const weightPercent = capacityKg > 0 ? round1((weightKg / capacityKg) * 100) : null;
  const volumePercent = bodyVolumeM3 > 0 ? round1((volumeM3 / bodyVolumeM3) * 100) : null;
  const numericLoad = [weightPercent, volumePercent].filter(v => v !== null);
  const maxPercent = numericLoad.length ? round1(Math.max(...numericLoad)) : null;
  let loadStatus = 'Не визначено';
  if (!hasAssignment) {
    loadStatus = 'Очікує призначення';
  } else if (maxPercent !== null && maxPercent > 100) {
    loadStatus = 'Перевантаження';
  } else if (maxPercent !== null && maxPercent >= 85) {
    loadStatus = 'Оптимальна';
  } else if (maxPercent !== null) {
    loadStatus = 'Недовантаження';
  }

  const delayDays = delayHours === null ? 0 : Math.max(0, delayHours / 24);
  const delayPenalty = round1(Math.min(30, delayDays * 5));
  const loadPenalty = maxPercent === null ? 0 : round1(Math.min(20, Math.max(0, maxPercent - 100) * 0.5));
  const assignmentPenalty = hasAssignment ? 0 : 10;
  const fulfillmentScore = Math.round(clamp(progress.percent - delayPenalty - loadPenalty - assignmentPenalty, 0, 100));

  let riskLevel = 'low';
  let riskLabel = 'Низький ризик';
  if (order.status === 'Нова заявка' && !hasAssignment) {
    riskLevel = 'medium';
    riskLabel = 'Очікує призначення';
  } else if (deadlineStatus === 'Прострочено' || loadStatus === 'Перевантаження') {
    riskLevel = 'high';
    riskLabel = 'Потребує уваги';
  } else if (fulfillmentScore < 80 || deadlineStatus === 'Є ризик' || !hasAssignment) {
    riskLevel = 'medium';
    riskLabel = 'Під контролем';
  }

  return {
    fulfillmentScore,
    riskLevel,
    riskLabel,
    deadline: {
      status: deadlineStatus,
      delayHours: formatDelayHours(delayHours),
      expectedDate: order.eta || 'Строк уточнюється',
      actualDate: order.actualDelivered || null
    },
    load: {
      weightPercent,
      volumePercent,
      maxPercent,
      status: loadStatus
    },
    formula: {
      progress: progress.percent,
      delayPenalty,
      loadPenalty,
      assignmentPenalty
    }
  };
}

function getFleet() {
  const vehicles = db.prepare(`
    SELECT
      a."Код_Авто" AS id,
      a."Внутрішній_Номер" AS code,
      a."Держ_Номер" AS plateNumber,
      a."Марка_Модель" AS brandModel,
      a."Тип_Пального" AS fuelType,
      a."Статус" AS status,
      s."ПІБ" AS driver
    FROM "Автомобілі" a
    LEFT JOIN "Співробітники" s ON s."Код_Співробітника" = a."Код_Водія"
    ORDER BY a."Внутрішній_Номер"
  `).all();

  const stats = {
    total: vehicles.length,
    free: vehicles.filter(v => v.status === 'Вільний').length,
    busy: vehicles.filter(v => v.status === 'Зайнятий').length
  };

  return { ok: true, stats, vehicles };
}

function getOrder(code) {
  const order = db.prepare(`
    SELECT
      z."Код_Замовлення" AS id,
      z."Номер_Замовлення" AS code,
      z."Статус" AS status,
      z."Місто_Відправлення" AS fromCity,
      z."Місто_Призначення" AS toCity,
      z."Очікувана_Доставка" AS eta,
      z."Текст_Потреби" AS requestText,
      z."Фактична_Дата_Доставки" AS actualDelivered,
      z."Загальна_Вага_кг" AS totalWeightKg,
      z."Загальний_Обєм_м3" AS totalVolumeM3,
      k."ПІБ" AS clientName,
      k."Назва_Компанії" AS company,
      manager."ПІБ" AS manager,
      a."Марка_Модель" AS truckModel,
      a."Держ_Номер" AS truckPlate,
      a."Вантажопідйомність_т" AS capacityTons,
      a."Обєм_Кузова_м3" AS bodyVolumeM3,
      driver."ПІБ" AS driver
    FROM "Замовлення" z
    LEFT JOIN "Клієнти" k ON k."Код_Клієнта" = z."Код_Клієнта"
    LEFT JOIN "Співробітники" manager ON manager."Код_Співробітника" = z."Код_Співробітника"
    LEFT JOIN "Автомобілі" a ON a."Код_Авто" = z."Код_Авто"
    LEFT JOIN "Співробітники" driver ON driver."Код_Співробітника" = a."Код_Водія"
    WHERE UPPER(z."Номер_Замовлення") = UPPER(?)
  `).get(code);

  if (!order) return null;

  const steps = db.prepare(`
    SELECT
      "Назва_Етапу" AS label,
      "Виконано" AS done,
      COALESCE("Дата_Етапу", '—') AS date
    FROM "Етапи_Доставки"
    WHERE "Код_Замовлення" = ?
    ORDER BY "Порядок_Етапу"
  `).all(order.id).map(step => ({
    label: step.label,
    done: step.done === 1,
    date: step.date
  }));

  const progress = calculateProgress(order.id);
  const analytics = calculateOrderAnalytics(order, progress);

  return {
    ok: true,
    order: {
      code: order.code,
      status: order.status,
      from: order.fromCity || '—',
      to: order.toCity || '—',
      eta: order.eta || 'Уточнюється',
      driver: order.driver || 'Очікує призначення',
      truck: order.truckModel ? `${order.truckModel} (${order.truckPlate})` : 'Очікує призначення',
      clientName: order.clientName,
      company: order.company,
      requestText: order.requestText,
      progress,
      analytics,
      steps
    }
  };
}

function createOrder(data) {
  const name = String(data.name || '').trim();
  const phone = String(data.phone || '').trim();
  const company = String(data.company || '').trim();
  const message = String(data.message || '').trim();

  if (!name || !phone || !message) {
    return { error: 'Заповніть обов’язкові поля' };
  }

  db.exec('BEGIN');
  try {
    const client = db.prepare(`
      INSERT INTO "Клієнти" ("ПІБ", "Назва_Компанії", "Телефон")
      VALUES (?, ?, ?)
    `).run(name, company, phone);

    const nextId = db.prepare('SELECT COALESCE(MAX("Код_Замовлення"), 0) + 1 AS nextId FROM "Замовлення"').get().nextId;
    const code = `ORD-${String(nextId).padStart(3, '0')}`;

    const order = db.prepare(`
      INSERT INTO "Замовлення"
        ("Номер_Замовлення", "Дата_Замовлення", "Код_Клієнта", "Код_Співробітника", "Код_Авто", "Місто_Відправлення", "Місто_Призначення", "Очікувана_Доставка", "Текст_Потреби", "Статус")
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(code, currentDateTime(), client.lastInsertRowid, 3, null, null, null, 'Уточнюється', message, 'Нова заявка');

    const addStep = db.prepare(`
      INSERT INTO "Етапи_Доставки" ("Код_Замовлення", "Порядок_Етапу", "Назва_Етапу", "Виконано", "Дата_Етапу")
      VALUES (?, ?, ?, ?, ?)
    `);
    addStep.run(order.lastInsertRowid, 1, 'Замовлення прийнято', 1, currentDateTime());
    addStep.run(order.lastInsertRowid, 2, 'Вантаж завантажено', 0, null);
    addStep.run(order.lastInsertRowid, 3, 'В дорозі', 0, null);
    addStep.run(order.lastInsertRowid, 4, 'Доставлено', 0, null);

    db.exec('COMMIT');
    return { ok: true, code };
  } catch (error) {
    db.exec('ROLLBACK');
    throw error;
  }
}

initDb();

const server = http.createServer(async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') {
    res.writeHead(204);
    res.end();
    return;
  }

  try {
    const url = new URL(req.url, `http://${req.headers.host}`);

    if (req.method === 'GET' && url.pathname === '/api/fleet') {
      json(res, 200, getFleet());
      return;
    }

    const orderProgressMatch = url.pathname.match(/^\/api\/orders\/([^/]+)\/progress$/);
    if (req.method === 'GET' && orderProgressMatch) {
      const found = getOrder(decodeURIComponent(orderProgressMatch[1]));
      if (!found) {
        json(res, 404, { ok: false, error: 'Замовлення не знайдено' });
        return;
      }
      json(res, 200, { ok: true, progress: found.order.progress });
      return;
    }

    const orderMatch = url.pathname.match(/^\/api\/orders\/([^/]+)$/);
    if (req.method === 'GET' && orderMatch) {
      const found = getOrder(decodeURIComponent(orderMatch[1]));
      if (!found) {
        json(res, 404, { ok: false, error: 'Замовлення не знайдено' });
        return;
      }
      json(res, 200, found);
      return;
    }

    if (req.method === 'POST' && (url.pathname === '/api/orders' || url.pathname === '/order')) {
      const body = await readBody(req);
      const data = JSON.parse(body || '{}');
      const result = createOrder(data);
      if (result.error) {
        json(res, 400, { ok: false, error: result.error });
        return;
      }
      json(res, 201, result);
      return;
    }

    if ((req.method === 'GET' || req.method === 'HEAD') && serveStatic(req, res, url)) {
      return;
    }

    json(res, 404, { ok: false, error: 'Not found' });
  } catch (error) {
    console.error(error);
    json(res, 500, { ok: false, error: 'Помилка сервера' });
  }
});

server.on('error', error => {
  if (error.code === 'EADDRINUSE') {
    console.error(`Порт ${PORT} вже зайнятий. Закрийте старий сервер або запустіть тільки один npm start.`);
    process.exit(1);
  }
  throw error;
});

server.listen(PORT, () => {
  console.log(`Joris Group API server: http://localhost:${PORT}`);
  console.log(`SQLite database: ${DB_FILE}`);
});
