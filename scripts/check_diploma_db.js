const { DatabaseSync } = require('node:sqlite');

const db = new DatabaseSync('joris_group.db');
db.exec('PRAGMA foreign_keys = ON');

function get(sql, ...params) {
  return db.prepare(sql).get(...params);
}

function all(sql, ...params) {
  return db.prepare(sql).all(...params);
}

const checks = {
  tables: get("SELECT COUNT(*) AS count FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'").count,
  views: get("SELECT COUNT(*) AS count FROM sqlite_master WHERE type='view'").count,
  clients: get('SELECT COUNT(*) AS count FROM "Клієнти"').count,
  employees: get('SELECT COUNT(*) AS count FROM "Співробітники"').count,
  vehicles: get('SELECT COUNT(*) AS count FROM "Автомобілі"').count,
  orders: get('SELECT COUNT(*) AS count FROM "Замовлення"').count,
  orderItems: get('SELECT COUNT(*) AS count FROM "Деталі_Замовлення"').count,
  deliverySteps: get('SELECT COUNT(*) AS count FROM "Етапи_Доставки"').count,
  fkErrors: all('PRAGMA foreign_key_check').length
};

console.log(JSON.stringify(checks, null, 2));
console.log('Fleet analytics:', JSON.stringify(get('SELECT * FROM "vw_Завантаженість_Автопарку"'), null, 2));
console.log('Order progress:', JSON.stringify(all(`
  SELECT "Номер_Замовлення", "Статус", "Усього_Етапів", "Виконано_Етапів", "Прогрес_Відсоток"
  FROM "vw_Прогрес_Замовлень"
  ORDER BY "Номер_Замовлення"
`), null, 2));

if (checks.fkErrors !== 0) {
  throw new Error('Foreign key check failed');
}
