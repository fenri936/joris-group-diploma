const fs = require('fs');
const path = require('path');
const { DatabaseSync } = require('node:sqlite');

const root = path.join(__dirname, '..');
const dbFile = path.join(root, 'joris_group.db');
const backupFile = path.join(root, `joris_group.backup_${new Date().toISOString().slice(0, 10)}.db`);

if (!fs.existsSync(dbFile)) {
  throw new Error(`Database not found: ${dbFile}`);
}

if (!fs.existsSync(backupFile)) {
  fs.copyFileSync(dbFile, backupFile);
  console.log(`Backup created: ${backupFile}`);
}

const db = new DatabaseSync(dbFile);
db.exec('PRAGMA foreign_keys = ON');

function q(name) {
  return `"${String(name).replaceAll('"', '""')}"`;
}

function hasColumn(table, column) {
  return db.prepare(`PRAGMA table_info(${q(table)})`).all().some(row => row.name === column);
}

function addColumn(table, columnSql) {
  const columnName = columnSql.trim().match(/^"([^"]+)"/)?.[1];
  if (!columnName) throw new Error(`Cannot parse column name: ${columnSql}`);
  if (!hasColumn(table, columnName)) {
    db.exec(`ALTER TABLE ${q(table)} ADD COLUMN ${columnSql}`);
  }
}

function scalar(sql, ...params) {
  return Object.values(db.prepare(sql).get(...params))[0];
}

function ensureClient(data) {
  const existing = db.prepare(`
    SELECT "Код_Клієнта" AS id FROM "Клієнти"
    WHERE "Назва_Компанії" = ? OR "Телефон" = ?
    LIMIT 1
  `).get(data.company, data.phone);

  if (existing) {
    db.prepare(`
      UPDATE "Клієнти"
      SET "ПІБ" = ?, "Назва_Компанії" = ?, "Телефон" = ?, "Адреса" = ?, "Email" = ?
      WHERE "Код_Клієнта" = ?
    `).run(data.name, data.company, data.phone, data.address, data.email, existing.id);
    return existing.id;
  }

  return db.prepare(`
    INSERT INTO "Клієнти" ("ПІБ", "Назва_Компанії", "Телефон", "Адреса", "Email")
    VALUES (?, ?, ?, ?, ?)
  `).run(data.name, data.company, data.phone, data.address, data.email).lastInsertRowid;
}

function ensureEmployee(data) {
  const names = [data.name, ...(data.aliases || [])];
  const placeholders = names.map(() => '?').join(', ');
  const matches = db.prepare(`
    SELECT "Код_Співробітника" AS id FROM "Співробітники"
    WHERE "ПІБ" IN (${placeholders})
    ORDER BY "Код_Співробітника"
  `).all(...names);

  if (matches.length > 0) {
    const canonicalId = matches[0].id;
    for (const duplicate of matches.slice(1)) {
      db.prepare('UPDATE "Автомобілі" SET "Код_Водія" = ? WHERE "Код_Водія" = ?').run(canonicalId, duplicate.id);
      db.prepare('UPDATE "Замовлення" SET "Код_Співробітника" = ? WHERE "Код_Співробітника" = ?').run(canonicalId, duplicate.id);
      db.prepare('DELETE FROM "Співробітники" WHERE "Код_Співробітника" = ?').run(duplicate.id);
    }

    db.prepare(`
      UPDATE "Співробітники"
      SET "Посада" = ?, "Дата_Прийняття" = ?, "Телефон" = ?, "Email" = ?, "Відділ" = ?, "Статус" = ?
      WHERE "Код_Співробітника" = ?
    `).run(data.position, data.hiredAt, data.phone, data.email, data.department, data.status, canonicalId);
    db.prepare('UPDATE "Співробітники" SET "ПІБ" = ? WHERE "Код_Співробітника" = ?').run(data.name, canonicalId);
    return canonicalId;
  }

  return db.prepare(`
    INSERT INTO "Співробітники" ("ПІБ", "Посада", "Дата_Прийняття", "Телефон", "Email", "Відділ", "Статус")
    VALUES (?, ?, ?, ?, ?, ?, ?)
  `).run(data.name, data.position, data.hiredAt, data.phone, data.email, data.department, data.status).lastInsertRowid;
}

function ensureVehicle(data) {
  const existing = db.prepare(`
    SELECT "Код_Авто" AS id FROM "Автомобілі"
    WHERE "Внутрішній_Номер" = ?
    LIMIT 1
  `).get(data.code);

  if (existing) {
    db.prepare(`
      UPDATE "Автомобілі"
      SET
        "Держ_Номер" = ?, "Марка_Модель" = ?, "Код_Водія" = ?, "Тип_Пального" = ?, "Статус" = ?,
        "Тип_Кузова" = ?, "Вантажопідйомність_т" = ?, "Обєм_Кузова_м3" = ?, "Рік_Випуску" = ?,
        "Пробіг_км" = ?, "Дата_Останнього_ТО" = ?, "Норма_Пального_л_100км" = ?
      WHERE "Код_Авто" = ?
    `).run(
      data.plate, data.model, data.driverId, data.fuel, data.status,
      data.bodyType, data.capacityTons, data.volumeM3, data.year,
      data.mileageKm, data.serviceDate, data.fuelNorm, existing.id
    );
    return existing.id;
  }

  return db.prepare(`
    INSERT INTO "Автомобілі"
      ("Внутрішній_Номер", "Держ_Номер", "Марка_Модель", "Код_Водія", "Тип_Пального", "Статус",
       "Тип_Кузова", "Вантажопідйомність_т", "Обєм_Кузова_м3", "Рік_Випуску", "Пробіг_км",
       "Дата_Останнього_ТО", "Норма_Пального_л_100км")
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  `).run(
    data.code, data.plate, data.model, data.driverId, data.fuel, data.status,
    data.bodyType, data.capacityTons, data.volumeM3, data.year, data.mileageKm,
    data.serviceDate, data.fuelNorm
  ).lastInsertRowid;
}

function ensureProduct(data) {
  const existing = db.prepare(`
    SELECT "Код_Товару" AS id FROM "Товари"
    WHERE "Назва_Товару" = ?
    LIMIT 1
  `).get(data.name);

  if (existing) {
    db.prepare(`
      UPDATE "Товари"
      SET "Категорія" = ?, "Од_Виміру" = ?, "Ціна_Закупівлі" = ?, "Ціна_Продажу" = ?,
          "Наявність" = ?, "Вага_кг" = ?, "Обєм_м3" = ?, "Температурний_Режим" = ?
      WHERE "Код_Товару" = ?
    `).run(data.category, data.unit, data.purchasePrice, data.salePrice, data.stock, data.weightKg, data.volumeM3, data.temperature, existing.id);
    return existing.id;
  }

  return db.prepare(`
    INSERT INTO "Товари"
      ("Назва_Товару", "Категорія", "Од_Виміру", "Ціна_Закупівлі", "Ціна_Продажу", "Наявність",
       "Вага_кг", "Обєм_м3", "Температурний_Режим")
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
  `).run(data.name, data.category, data.unit, data.purchasePrice, data.salePrice, data.stock, data.weightKg, data.volumeM3, data.temperature).lastInsertRowid;
}

function ensureSupplier(data) {
  const existing = db.prepare(`
    SELECT "Код_Постачальника" AS id FROM "Постачальники"
    WHERE "Назва_Постачальника" = ?
    LIMIT 1
  `).get(data.name);

  if (existing) {
    db.prepare(`
      UPDATE "Постачальники"
      SET "Контактна_Особа" = ?, "Телефон" = ?, "Email" = ?, "Адреса" = ?, "Умови_Оплати" = ?
      WHERE "Код_Постачальника" = ?
    `).run(data.contact, data.phone, data.email, data.address, data.paymentTerms, existing.id);
    return existing.id;
  }

  return db.prepare(`
    INSERT INTO "Постачальники"
      ("Назва_Постачальника", "Контактна_Особа", "Телефон", "Email", "Адреса", "Умови_Оплати")
    VALUES (?, ?, ?, ?, ?, ?)
  `).run(data.name, data.contact, data.phone, data.email, data.address, data.paymentTerms).lastInsertRowid;
}

function ensureSupply(data) {
  const existing = db.prepare(`
    SELECT "Код_Поставки" AS id FROM "Поставки"
    WHERE "Дата_Поставки" = ? AND "Код_Постачальника" = ? AND "Код_Товару" = ?
    LIMIT 1
  `).get(data.date, data.supplierId, data.productId);

  if (existing) {
    db.prepare(`
      UPDATE "Поставки"
      SET "Кількість_Отримано" = ?, "Вартість_Партії" = ?, "Номер_Накладної" = ?, "Статус_Оплати" = ?
      WHERE "Код_Поставки" = ?
    `).run(data.quantity, data.amount, data.invoice, data.paymentStatus, existing.id);
    return existing.id;
  }

  return db.prepare(`
    INSERT INTO "Поставки"
      ("Дата_Поставки", "Код_Постачальника", "Код_Товару", "Кількість_Отримано", "Вартість_Партії",
       "Номер_Накладної", "Статус_Оплати")
    VALUES (?, ?, ?, ?, ?, ?, ?)
  `).run(data.date, data.supplierId, data.productId, data.quantity, data.amount, data.invoice, data.paymentStatus).lastInsertRowid;
}

function ensureOrder(data) {
  const existing = db.prepare(`
    SELECT "Код_Замовлення" AS id FROM "Замовлення"
    WHERE "Номер_Замовлення" = ?
    LIMIT 1
  `).get(data.number);

  if (existing) {
    db.prepare(`
      UPDATE "Замовлення"
      SET
        "Дата_Замовлення" = ?, "Код_Клієнта" = ?, "Код_Співробітника" = ?, "Код_Авто" = ?,
        "Місто_Відправлення" = ?, "Місто_Призначення" = ?, "Очікувана_Доставка" = ?,
        "Текст_Потреби" = ?, "Статус" = ?, "Планова_Дата_Виїзду" = ?, "Фактична_Дата_Виїзду" = ?,
        "Фактична_Дата_Доставки" = ?, "Відстань_км" = ?, "Пріоритет" = ?, "Тип_Вантажу" = ?,
        "Загальна_Вага_кг" = ?, "Загальний_Обєм_м3" = ?, "Планова_Вартість" = ?, "Фактична_Вартість" = ?
      WHERE "Код_Замовлення" = ?
    `).run(
      data.date, data.clientId, data.managerId, data.vehicleId, data.from, data.to, data.eta,
      data.request, data.status, data.plannedDepart, data.actualDepart, data.actualDelivered,
      data.distanceKm, data.priority, data.cargoType, data.weightKg, data.volumeM3,
      data.plannedCost, data.actualCost, existing.id
    );
    return existing.id;
  }

  return db.prepare(`
    INSERT INTO "Замовлення"
      ("Номер_Замовлення", "Дата_Замовлення", "Код_Клієнта", "Код_Співробітника", "Код_Авто",
       "Місто_Відправлення", "Місто_Призначення", "Очікувана_Доставка", "Текст_Потреби", "Статус",
       "Планова_Дата_Виїзду", "Фактична_Дата_Виїзду", "Фактична_Дата_Доставки", "Відстань_км",
       "Пріоритет", "Тип_Вантажу", "Загальна_Вага_кг", "Загальний_Обєм_м3", "Планова_Вартість", "Фактична_Вартість")
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  `).run(
    data.number, data.date, data.clientId, data.managerId, data.vehicleId, data.from, data.to,
    data.eta, data.request, data.status, data.plannedDepart, data.actualDepart, data.actualDelivered,
    data.distanceKm, data.priority, data.cargoType, data.weightKg, data.volumeM3,
    data.plannedCost, data.actualCost
  ).lastInsertRowid;
}

function replaceOrderItems(orderId, items) {
  db.prepare('DELETE FROM "Деталі_Замовлення" WHERE "Код_Замовлення" = ?').run(orderId);
  const insert = db.prepare(`
    INSERT INTO "Деталі_Замовлення"
      ("Код_Замовлення", "Код_Товару", "Кількість", "Сума_Рядка", "Знижка_Відсоток")
    VALUES (?, ?, ?, ?, ?)
  `);
  for (const item of items) {
    insert.run(orderId, item.productId, item.quantity, item.amount, item.discount || 0);
  }
}

function replaceOrderSteps(orderId, steps) {
  db.prepare('DELETE FROM "Етапи_Доставки" WHERE "Код_Замовлення" = ?').run(orderId);
  const insert = db.prepare(`
    INSERT INTO "Етапи_Доставки"
      ("Код_Замовлення", "Порядок_Етапу", "Назва_Етапу", "Виконано", "Дата_Етапу", "Планова_Дата", "Коментар")
    VALUES (?, ?, ?, ?, ?, ?, ?)
  `);
  steps.forEach((step, index) => {
    insert.run(orderId, index + 1, step.name, step.done, step.actualDate, step.plannedDate, step.comment);
  });
}

db.exec('BEGIN');
try {
  addColumn('Співробітники', '"Телефон" TEXT');
  addColumn('Співробітники', '"Email" TEXT');
  addColumn('Співробітники', '"Відділ" TEXT DEFAULT \'Логістика\'');
  addColumn('Співробітники', '"Статус" TEXT DEFAULT \'Працює\'');

  addColumn('Автомобілі', '"Тип_Кузова" TEXT');
  addColumn('Автомобілі', '"Вантажопідйомність_т" REAL DEFAULT 0');
  addColumn('Автомобілі', '"Обєм_Кузова_м3" REAL DEFAULT 0');
  addColumn('Автомобілі', '"Рік_Випуску" INTEGER');
  addColumn('Автомобілі', '"Пробіг_км" INTEGER DEFAULT 0');
  addColumn('Автомобілі', '"Дата_Останнього_ТО" TEXT');
  addColumn('Автомобілі', '"Норма_Пального_л_100км" REAL DEFAULT 0');

  addColumn('Товари', '"Вага_кг" REAL DEFAULT 0');
  addColumn('Товари', '"Обєм_м3" REAL DEFAULT 0');
  addColumn('Товари', '"Температурний_Режим" TEXT DEFAULT \'Звичайний\'');

  addColumn('Постачальники', '"Email" TEXT');
  addColumn('Постачальники', '"Адреса" TEXT');
  addColumn('Постачальники', '"Умови_Оплати" TEXT');

  addColumn('Поставки', '"Номер_Накладної" TEXT');
  addColumn('Поставки', '"Статус_Оплати" TEXT DEFAULT \'Очікує оплати\'');

  addColumn('Замовлення', '"Планова_Дата_Виїзду" TEXT');
  addColumn('Замовлення', '"Фактична_Дата_Виїзду" TEXT');
  addColumn('Замовлення', '"Фактична_Дата_Доставки" TEXT');
  addColumn('Замовлення', '"Відстань_км" INTEGER DEFAULT 0');
  addColumn('Замовлення', '"Пріоритет" TEXT DEFAULT \'Стандартний\'');
  addColumn('Замовлення', '"Тип_Вантажу" TEXT');
  addColumn('Замовлення', '"Загальна_Вага_кг" REAL DEFAULT 0');
  addColumn('Замовлення', '"Загальний_Обєм_м3" REAL DEFAULT 0');
  addColumn('Замовлення', '"Планова_Вартість" REAL DEFAULT 0');
  addColumn('Замовлення', '"Фактична_Вартість" REAL DEFAULT 0');

  addColumn('Деталі_Замовлення', '"Знижка_Відсоток" REAL DEFAULT 0');

  addColumn('Етапи_Доставки', '"Планова_Дата" TEXT');
  addColumn('Етапи_Доставки', '"Коментар" TEXT');

  db.exec(`
    CREATE INDEX IF NOT EXISTS "idx_Замовлення_Номер" ON "Замовлення" ("Номер_Замовлення");
    CREATE INDEX IF NOT EXISTS "idx_Замовлення_Клієнт" ON "Замовлення" ("Код_Клієнта");
    CREATE INDEX IF NOT EXISTS "idx_Замовлення_Авто" ON "Замовлення" ("Код_Авто");
    CREATE INDEX IF NOT EXISTS "idx_Етапи_Замовлення" ON "Етапи_Доставки" ("Код_Замовлення", "Порядок_Етапу");
    CREATE INDEX IF NOT EXISTS "idx_Деталі_Замовлення" ON "Деталі_Замовлення" ("Код_Замовлення");
    CREATE INDEX IF NOT EXISTS "idx_Поставки_Товар" ON "Поставки" ("Код_Товару");
  `);

  const employees = {
    driver1: ensureEmployee({ name: 'Петренко Олександр Васильович', aliases: ['Петренко О. В.'], position: 'Водій-експедитор', hiredAt: '12.02.2022', phone: '+38 (067) 410-12-01', email: 'petrenko@joris-group.ua', department: 'Транспортний відділ', status: 'Працює' }),
    driver2: ensureEmployee({ name: 'Коваленко Максим Сергійович', aliases: ['Коваленко М. С.'], position: 'Водій-експедитор', hiredAt: '04.09.2021', phone: '+38 (050) 410-12-02', email: 'kovalenko@joris-group.ua', department: 'Транспортний відділ', status: 'Працює' }),
    driver3: ensureEmployee({ name: 'Бондаренко Андрій Ігорович', position: 'Водій-експедитор', hiredAt: '16.06.2023', phone: '+38 (063) 410-12-03', email: 'bondarenko@joris-group.ua', department: 'Транспортний відділ', status: 'Працює' }),
    driver4: ensureEmployee({ name: 'Шевченко Денис Олегович', position: 'Водій-експедитор', hiredAt: '28.03.2024', phone: '+38 (098) 410-12-04', email: 'shevchenko@joris-group.ua', department: 'Транспортний відділ', status: 'Працює' }),
    manager1: ensureEmployee({ name: 'Мельник Анна Петрівна', aliases: ['Мельник А. П.'], position: 'Логіст', hiredAt: '18.01.2023', phone: '+38 (044) 410-12-10', email: 'melnyk@joris-group.ua', department: 'Логістика', status: 'Працює' }),
    manager2: ensureEmployee({ name: 'Гриценко Олена Миколаївна', position: 'Менеджер з клієнтського сервісу', hiredAt: '07.08.2022', phone: '+38 (044) 410-12-11', email: 'hrytsenko@joris-group.ua', department: 'Продажі', status: 'Працює' }),
    mechanic: ensureEmployee({ name: 'Романюк Сергій Вікторович', position: 'Механік', hiredAt: '11.11.2020', phone: '+38 (044) 410-12-12', email: 'romaniuk@joris-group.ua', department: 'Сервіс', status: 'Працює' })
  };

  const clients = {
    prom: ensureClient({ name: 'Іваненко Іван Іванович', company: 'ТОВ "ПромПостач"', phone: '+38 (067) 111-22-33', address: 'м. Київ, вул. Промислова, 14', email: 'office@prompostach.ua' }),
    bud: ensureClient({ name: 'Сидоренко Марина Олегівна', company: 'ТОВ "БудСервіс"', phone: '+38 (050) 222-33-44', address: 'м. Харків, просп. Героїв Харкова, 112', email: 'logistics@budservice.ua' }),
    agro: ensureClient({ name: 'Кравчук Олег Степанович', company: 'ПП "АгроМаркет-Поділля"', phone: '+38 (097) 330-41-55', address: 'м. Вінниця, вул. Хмельницьке шосе, 23', email: 'supply@agromarket.vn.ua' }),
    retail: ensureClient({ name: 'Нечай Катерина Романівна', company: 'ТОВ "Рітейл Плюс"', phone: '+38 (073) 548-19-02', address: 'м. Львів, вул. Городоцька, 286', email: 'logistic@retailplus.ua' }),
    pharma: ensureClient({ name: 'Білик Тарас Андрійович', company: 'ТОВ "МедЛогістик"', phone: '+38 (066) 749-30-77', address: 'м. Одеса, вул. Аеропортівська, 9', email: 'orders@medlogistic.ua' }),
    metal: ensureClient({ name: 'Демченко Юлія Вікторівна', company: 'АТ "МеталСервіс Дніпро"', phone: '+38 (056) 790-44-18', address: 'м. Дніпро, вул. Курсантська, 7', email: 'dispatch@metalservice.dp.ua' })
  };

  const vehicles = {
    trk1: ensureVehicle({ code: 'TRK-001', plate: 'AA 1234 BB', model: 'Mercedes-Benz Actros 1845', driverId: employees.driver1, fuel: 'Дизель', status: 'Зайнятий', bodyType: 'Тентований напівпричіп', capacityTons: 20, volumeM3: 92, year: 2020, mileageKm: 312450, serviceDate: '05.05.2026', fuelNorm: 29.5 }),
    trk2: ensureVehicle({ code: 'TRK-002', plate: 'AA 5678 CC', model: 'MAN TGX 18.500', driverId: employees.driver2, fuel: 'Дизель', status: 'Вільний', bodyType: 'Ізотермічний фургон', capacityTons: 18, volumeM3: 86, year: 2019, mileageKm: 405800, serviceDate: '17.04.2026', fuelNorm: 30.2 }),
    trk3: ensureVehicle({ code: 'TRK-003', plate: 'AK 9012 DD', model: 'Volvo FH16', driverId: employees.driver3, fuel: 'Дизель', status: 'Вільний', bodyType: 'Рефрижератор', capacityTons: 19, volumeM3: 88, year: 2021, mileageKm: 221300, serviceDate: '12.05.2026', fuelNorm: 31.1 }),
    trk4: ensureVehicle({ code: 'TRK-004', plate: 'AH 3456 EE', model: 'DAF XF 480', driverId: employees.driver4, fuel: 'Дизель', status: 'Зайнятий', bodyType: 'Тентований напівпричіп', capacityTons: 20, volumeM3: 90, year: 2022, mileageKm: 178900, serviceDate: '19.05.2026', fuelNorm: 28.8 }),
    trk5: ensureVehicle({ code: 'TRK-005', plate: 'AM 7890 FF', model: 'Scania R500', driverId: employees.driver1, fuel: 'Дизель', status: 'Вільний', bodyType: 'Бортова платформа', capacityTons: 21, volumeM3: 70, year: 2018, mileageKm: 468200, serviceDate: '24.04.2026', fuelNorm: 32.4 }),
    trk6: ensureVehicle({ code: 'TRK-006', plate: 'AE 1020 KK', model: 'Renault Trucks T High', driverId: null, fuel: 'Дизель', status: 'Вільний', bodyType: 'Тентований напівпричіп', capacityTons: 20, volumeM3: 92, year: 2020, mileageKm: 295600, serviceDate: '08.05.2026', fuelNorm: 29.7 }),
    trk7: ensureVehicle({ code: 'TRK-007', plate: 'BC 4455 HA', model: 'Iveco S-Way', driverId: null, fuel: 'Дизель', status: 'Вільний', bodyType: 'Фургон', capacityTons: 12, volumeM3: 55, year: 2023, mileageKm: 86400, serviceDate: '15.05.2026', fuelNorm: 24.9 }),
    trk8: ensureVehicle({ code: 'TRK-008', plate: 'AX 7788 IK', model: 'Ford Cargo 1848T', driverId: employees.driver2, fuel: 'Дизель', status: 'Зайнятий', bodyType: 'Контейнеровоз', capacityTons: 18, volumeM3: 76, year: 2019, mileageKm: 388100, serviceDate: '03.05.2026', fuelNorm: 30.8 })
  };

  const products = {
    fuel: ensureProduct({ name: 'Дизельне пальне Євро-5', category: 'Паливо', unit: 'л', purchasePrice: 48.20, salePrice: 52.90, stock: 12000, weightKg: 0.84, volumeM3: 0.001, temperature: 'Звичайний' }),
    oil: ensureProduct({ name: 'Моторна олива 10W-40', category: 'Автотовари', unit: 'л', purchasePrice: 135.00, salePrice: 168.00, stock: 240, weightKg: 0.9, volumeM3: 0.001, temperature: 'Звичайний' }),
    filters: ensureProduct({ name: 'Комплект паливних фільтрів', category: 'Запчастини', unit: 'компл.', purchasePrice: 920.00, salePrice: 1180.00, stock: 65, weightKg: 2.4, volumeM3: 0.012, temperature: 'Звичайний' }),
    pallets: ensureProduct({ name: 'Палетований будівельний інструмент', category: 'Будівельні товари', unit: 'палета', purchasePrice: 6100.00, salePrice: 7350.00, stock: 42, weightKg: 480, volumeM3: 1.8, temperature: 'Звичайний' }),
    food: ensureProduct({ name: 'Продукти харчування тривалого зберігання', category: 'FMCG', unit: 'палета', purchasePrice: 4200.00, salePrice: 5100.00, stock: 80, weightKg: 350, volumeM3: 1.5, temperature: '+5...+20 C' }),
    pharma: ensureProduct({ name: 'Медичні витратні матеріали', category: 'Медицина', unit: 'короб', purchasePrice: 780.00, salePrice: 960.00, stock: 520, weightKg: 8, volumeM3: 0.06, temperature: '+15...+25 C' }),
    metal: ensureProduct({ name: 'Металопрокат оцинкований', category: 'Метал', unit: 'т', purchasePrice: 28500.00, salePrice: 32100.00, stock: 36, weightKg: 1000, volumeM3: 0.42, temperature: 'Звичайний' })
  };

  const suppliers = {
    nafta: ensureSupplier({ name: 'ТОВ "НафтоПостач"', contact: 'Гнатюк Ігор Романович', phone: '+38 (044) 111-10-10', email: 'sales@naftopostach.ua', address: 'м. Київ, вул. Бориспільська, 17', paymentTerms: 'Післяплата 7 днів' }),
    autodetal: ensureSupplier({ name: 'ТОВ "АвтоДеталь"', contact: 'Романюк Світлана Вікторівна', phone: '+38 (056) 222-20-20', email: 'orders@autodetal.ua', address: 'м. Дніпро, вул. Робоча, 89', paymentTerms: 'Передплата 50%' }),
    transpack: ensureSupplier({ name: 'ТОВ "ТрансПак Сервіс"', contact: 'Литвин Павло Сергійович', phone: '+38 (032) 244-18-77', email: 'office@transpack.ua', address: 'м. Львів, вул. Зелена, 238', paymentTerms: 'Післяплата 14 днів' })
  };

  ensureSupply({ date: '20.04.2026', supplierId: suppliers.nafta, productId: products.fuel, quantity: 8000, amount: 385600, invoice: 'NP-2026-0418', paymentStatus: 'Оплачено' });
  ensureSupply({ date: '22.04.2026', supplierId: suppliers.autodetal, productId: products.oil, quantity: 120, amount: 16200, invoice: 'AD-2026-0221', paymentStatus: 'Оплачено' });
  ensureSupply({ date: '06.05.2026', supplierId: suppliers.autodetal, productId: products.filters, quantity: 45, amount: 41400, invoice: 'AD-2026-0506', paymentStatus: 'Очікує оплати' });
  ensureSupply({ date: '10.05.2026', supplierId: suppliers.transpack, productId: products.food, quantity: 36, amount: 151200, invoice: 'TP-2026-0510', paymentStatus: 'Оплачено' });
  ensureSupply({ date: '14.05.2026', supplierId: suppliers.transpack, productId: products.pharma, quantity: 240, amount: 187200, invoice: 'TP-2026-0514', paymentStatus: 'Частково оплачено' });

  const orders = [
    {
      data: { number: 'ORD-001', date: '25.04.2026', clientId: clients.prom, managerId: employees.manager1, vehicleId: vehicles.trk1, from: 'Київ', to: 'Дніпро', eta: '28.04.2026, 18:00', request: 'Доставка партії дизельного пального для виробничого майданчика', status: 'В дорозі', plannedDepart: '26.04.2026 08:00', actualDepart: '26.04.2026 08:35', actualDelivered: null, distanceKm: 480, priority: 'Високий', cargoType: 'Паливо', weightKg: 16800, volumeM3: 20, plannedCost: 158700, actualCost: 159800 },
      items: [{ productId: products.fuel, quantity: 20000, amount: 1058000 }],
      steps: [
        { name: 'Замовлення прийнято', done: 1, plannedDate: '25.04.2026 10:00', actualDate: '25.04.2026 10:15', comment: 'Заявку погоджено з клієнтом' },
        { name: 'Вантаж завантажено', done: 1, plannedDate: '26.04.2026 08:00', actualDate: '26.04.2026 08:35', comment: 'Завантаження виконано на складі Київ' },
        { name: 'В дорозі', done: 1, plannedDate: '26.04.2026 09:00', actualDate: '26.04.2026 09:10', comment: 'Автомобіль рухається маршрутом Київ-Дніпро' },
        { name: 'Доставлено', done: 0, plannedDate: '28.04.2026 18:00', actualDate: null, comment: 'Очікується прибуття на склад клієнта' }
      ]
    },
    {
      data: { number: 'ORD-002', date: '22.04.2026', clientId: clients.bud, managerId: employees.manager1, vehicleId: vehicles.trk4, from: 'Харків', to: 'Одеса', eta: '26.04.2026, 14:30', request: 'Поставка автотоварів і сервісних комплектів', status: 'Доставлено', plannedDepart: '23.04.2026 07:30', actualDepart: '23.04.2026 07:20', actualDelivered: '26.04.2026 13:55', distanceKm: 720, priority: 'Стандартний', cargoType: 'Автотовари', weightKg: 720, volumeM3: 5.4, plannedCost: 13440, actualCost: 13290 },
      items: [{ productId: products.oil, quantity: 80, amount: 13440 }, { productId: products.filters, quantity: 12, amount: 14160 }],
      steps: [
        { name: 'Замовлення прийнято', done: 1, plannedDate: '22.04.2026 12:00', actualDate: '22.04.2026 11:45', comment: 'Заявку зареєстровано' },
        { name: 'Вантаж завантажено', done: 1, plannedDate: '23.04.2026 07:30', actualDate: '23.04.2026 07:20', comment: 'Завантаження без відхилень' },
        { name: 'В дорозі', done: 1, plannedDate: '23.04.2026 08:00', actualDate: '23.04.2026 08:05', comment: 'Маршрут Харків-Одеса' },
        { name: 'Доставлено', done: 1, plannedDate: '26.04.2026 14:30', actualDate: '26.04.2026 13:55', comment: 'Доставлено раніше плану' }
      ]
    },
    {
      data: { number: 'ORD-003', date: '12.05.2026', clientId: clients.retail, managerId: employees.manager2, vehicleId: vehicles.trk3, from: 'Львів', to: 'Київ', eta: '14.05.2026, 11:00', request: 'Міжміська доставка палетованих FMCG-товарів у торговельну мережу', status: 'Доставлено', plannedDepart: '13.05.2026 06:00', actualDepart: '13.05.2026 06:05', actualDelivered: '14.05.2026 10:40', distanceKm: 540, priority: 'Стандартний', cargoType: 'FMCG', weightKg: 5600, volumeM3: 24, plannedCost: 91800, actualCost: 91250 },
      items: [{ productId: products.food, quantity: 16, amount: 81600 }],
      steps: [
        { name: 'Замовлення прийнято', done: 1, plannedDate: '12.05.2026 15:00', actualDate: '12.05.2026 14:50', comment: 'Підтверджено часове вікно складу' },
        { name: 'Вантаж завантажено', done: 1, plannedDate: '13.05.2026 06:00', actualDate: '13.05.2026 06:05', comment: 'Контроль температури виконано' },
        { name: 'В дорозі', done: 1, plannedDate: '13.05.2026 06:30', actualDate: '13.05.2026 06:35', comment: 'Рух через Рівне-Житомир' },
        { name: 'Доставлено', done: 1, plannedDate: '14.05.2026 11:00', actualDate: '14.05.2026 10:40', comment: 'Вантаж прийнято без зауважень' }
      ]
    },
    {
      data: { number: 'ORD-004', date: '18.05.2026', clientId: clients.pharma, managerId: employees.manager2, vehicleId: vehicles.trk8, from: 'Одеса', to: 'Хмельницький', eta: '21.05.2026, 16:00', request: 'Доставка медичних витратних матеріалів з контрольованим температурним режимом', status: 'В дорозі', plannedDepart: '19.05.2026 09:00', actualDepart: '19.05.2026 09:25', actualDelivered: null, distanceKm: 625, priority: 'Високий', cargoType: 'Медицина', weightKg: 1920, volumeM3: 14.4, plannedCost: 116500, actualCost: 117200 },
      items: [{ productId: products.pharma, quantity: 240, amount: 230400 }],
      steps: [
        { name: 'Замовлення прийнято', done: 1, plannedDate: '18.05.2026 13:00', actualDate: '18.05.2026 12:42', comment: 'Погоджено температурний режим' },
        { name: 'Вантаж завантажено', done: 1, plannedDate: '19.05.2026 09:00', actualDate: '19.05.2026 09:25', comment: 'Виконано фотофіксацію пломб' },
        { name: 'В дорозі', done: 1, plannedDate: '19.05.2026 09:30', actualDate: '19.05.2026 09:45', comment: 'Проміжний контроль температури в нормі' },
        { name: 'Доставлено', done: 0, plannedDate: '21.05.2026 16:00', actualDate: null, comment: 'Очікується розвантаження' }
      ]
    },
    {
      data: { number: 'ORD-005', date: '24.05.2026', clientId: clients.metal, managerId: employees.manager1, vehicleId: vehicles.trk5, from: 'Дніпро', to: 'Черкаси', eta: '29.05.2026, 12:00', request: 'Перевезення металопрокату на виробничу дільницю', status: 'В дорозі', plannedDepart: '28.05.2026 07:00', actualDepart: '28.05.2026 07:15', actualDelivered: null, distanceKm: 320, priority: 'Стандартний', cargoType: 'Метал', weightKg: 18000, volumeM3: 7.6, plannedCost: 74500, actualCost: 74800 },
      items: [{ productId: products.metal, quantity: 18, amount: 577800 }],
      steps: [
        { name: 'Замовлення прийнято', done: 1, plannedDate: '24.05.2026 16:00', actualDate: '24.05.2026 15:30', comment: 'Погоджено тип кузова' },
        { name: 'Вантаж завантажено', done: 1, plannedDate: '28.05.2026 07:00', actualDate: '28.05.2026 07:15', comment: 'Вантаж закріплено ременями' },
        { name: 'В дорозі', done: 1, plannedDate: '28.05.2026 07:30', actualDate: '28.05.2026 07:40', comment: 'Маршрут Дніпро-Черкаси' },
        { name: 'Доставлено', done: 0, plannedDate: '29.05.2026 12:00', actualDate: null, comment: 'Заплановане прибуття завтра' }
      ]
    },
    {
      data: { number: 'ORD-006', date: '27.05.2026', clientId: clients.agro, managerId: employees.manager2, vehicleId: null, from: 'Вінниця', to: 'Тернопіль', eta: 'Уточнюється', request: 'Заявка на перевезення аграрного обладнання, потрібен підбір транспорту', status: 'Нова заявка', plannedDepart: null, actualDepart: null, actualDelivered: null, distanceKm: 220, priority: 'Стандартний', cargoType: 'Обладнання', weightKg: 6400, volumeM3: 32, plannedCost: 0, actualCost: 0 },
      items: [{ productId: products.pallets, quantity: 8, amount: 58800 }],
      steps: [
        { name: 'Замовлення прийнято', done: 1, plannedDate: '27.05.2026 17:00', actualDate: '27.05.2026 16:48', comment: 'Очікує розрахунку маршруту' },
        { name: 'Вантаж завантажено', done: 0, plannedDate: null, actualDate: null, comment: 'Після призначення автомобіля' },
        { name: 'В дорозі', done: 0, plannedDate: null, actualDate: null, comment: 'Не розпочато' },
        { name: 'Доставлено', done: 0, plannedDate: null, actualDate: null, comment: 'Не розпочато' }
      ]
    }
  ];

  for (const order of orders) {
    const orderId = ensureOrder(order.data);
    replaceOrderItems(orderId, order.items);
    replaceOrderSteps(orderId, order.steps);
  }

  db.exec(`
    DROP VIEW IF EXISTS "vw_Прогрес_Замовлень";
    CREATE VIEW "vw_Прогрес_Замовлень" AS
    SELECT
      z."Код_Замовлення",
      z."Номер_Замовлення",
      z."Статус",
      z."Місто_Відправлення",
      z."Місто_Призначення",
      COUNT(e."Код_Етапу") AS "Усього_Етапів",
      SUM(CASE WHEN e."Виконано" = 1 THEN 1 ELSE 0 END) AS "Виконано_Етапів",
      ROUND(
        CASE WHEN COUNT(e."Код_Етапу") = 0 THEN 0
             ELSE 100.0 * SUM(CASE WHEN e."Виконано" = 1 THEN 1 ELSE 0 END) / COUNT(e."Код_Етапу")
        END,
        2
      ) AS "Прогрес_Відсоток"
    FROM "Замовлення" z
    LEFT JOIN "Етапи_Доставки" e ON e."Код_Замовлення" = z."Код_Замовлення"
    GROUP BY z."Код_Замовлення";

    DROP VIEW IF EXISTS "vw_Завантаженість_Автопарку";
    CREATE VIEW "vw_Завантаженість_Автопарку" AS
    SELECT
      COUNT(*) AS "Усього_Авто",
      SUM(CASE WHEN "Статус" = 'Вільний' THEN 1 ELSE 0 END) AS "Вільні_Авто",
      SUM(CASE WHEN "Статус" = 'Зайнятий' THEN 1 ELSE 0 END) AS "Зайняті_Авто",
      ROUND(100.0 * SUM(CASE WHEN "Статус" = 'Зайнятий' THEN 1 ELSE 0 END) / COUNT(*), 2) AS "Завантаженість_Відсоток"
    FROM "Автомобілі";

    DROP VIEW IF EXISTS "vw_Активні_Маршрути";
    CREATE VIEW "vw_Активні_Маршрути" AS
    SELECT
      z."Номер_Замовлення",
      k."Назва_Компанії" AS "Клієнт",
      z."Місто_Відправлення" || ' - ' || z."Місто_Призначення" AS "Маршрут",
      a."Внутрішній_Номер" AS "Авто",
      a."Держ_Номер",
      s."ПІБ" AS "Водій",
      z."Відстань_км",
      z."Загальна_Вага_кг",
      z."Статус",
      p."Прогрес_Відсоток"
    FROM "Замовлення" z
    LEFT JOIN "Клієнти" k ON k."Код_Клієнта" = z."Код_Клієнта"
    LEFT JOIN "Автомобілі" a ON a."Код_Авто" = z."Код_Авто"
    LEFT JOIN "Співробітники" s ON s."Код_Співробітника" = a."Код_Водія"
    LEFT JOIN "vw_Прогрес_Замовлень" p ON p."Код_Замовлення" = z."Код_Замовлення"
    WHERE z."Статус" IN ('Нова заявка', 'В дорозі');

    DROP VIEW IF EXISTS "vw_Фінанси_Замовлень";
    CREATE VIEW "vw_Фінанси_Замовлень" AS
    SELECT
      z."Номер_Замовлення",
      k."Назва_Компанії" AS "Клієнт",
      z."Планова_Вартість",
      z."Фактична_Вартість",
      COALESCE(SUM(d."Сума_Рядка"), 0) AS "Сума_Товарних_Позицій",
      ROUND(z."Фактична_Вартість" - z."Планова_Вартість", 2) AS "Відхилення_Логістики"
    FROM "Замовлення" z
    LEFT JOIN "Клієнти" k ON k."Код_Клієнта" = z."Код_Клієнта"
    LEFT JOIN "Деталі_Замовлення" d ON d."Код_Замовлення" = z."Код_Замовлення"
    GROUP BY z."Код_Замовлення";
  `);

  const fkErrors = db.prepare('PRAGMA foreign_key_check').all();
  if (fkErrors.length > 0) {
    throw new Error(`Foreign key check failed: ${JSON.stringify(fkErrors)}`);
  }

  db.exec('COMMIT');

  console.log('Database prepared for diploma use.');
  console.log(`Tables: ${scalar("SELECT COUNT(*) FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")}`);
  console.log(`Views: ${scalar("SELECT COUNT(*) FROM sqlite_master WHERE type='view'")}`);
  console.log(`Orders: ${scalar('SELECT COUNT(*) FROM "Замовлення"')}`);
  console.log(`Vehicles: ${scalar('SELECT COUNT(*) FROM "Автомобілі"')}`);
  console.log(`Fleet utilization: ${scalar('SELECT "Завантаженість_Відсоток" FROM "vw_Завантаженість_Автопарку"')}%`);
} catch (error) {
  db.exec('ROLLBACK');
  throw error;
}
