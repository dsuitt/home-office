// Checks the parts of HomeMoney.gs that do not need Google Sheets:  node sheets/test_script.js
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const m = { exports: {} };
new Function('module', fs.readFileSync(path.join(__dirname, 'HomeMoney.gs'), 'utf8'))(m);
const g = m.exports;
const same = (a, b) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), JSON.parse(JSON.stringify(b)));
const day = (y, mo, d) => new Date(y, mo - 1, d);

// Monarch: columns pass straight through, signs kept
let r = g.convertRows(['Date', 'Merchant', 'Category', 'Account', 'Original Statement', 'Notes', 'Amount', 'Tags'],
  [['2026-03-05', 'Shell', 'Gas', 'Visa', 'SHELL OIL 1', '', -41.5, ''], ['2026-03-01', 'Acme', 'Paychecks', 'Checking', 'PAYROLL', 'note', '3,100.00', 'x']]);
assert.strictEqual(r.source, 'Monarch');
same(r.rows[0], [day(2026, 3, 5), 'Shell', 'Gas', 'Visa', 'SHELL OIL 1', '', -41.5, '']);
assert.strictEqual(r.rows[1][6], 3100);

// YNAB: outflow and inflow columns become one signed amount
r = g.convertRows(['Account', 'Flag', 'Date', 'Payee', 'Category Group/Category', 'Category Group', 'Category', 'Memo', 'Outflow', 'Inflow', 'Cleared'],
  [['Checking', '', '03/05/2026', 'Shell', 'Car: Gas', 'Car', 'Gas', 'fill up', '$41.50', '$0.00', 'Cleared'], ['Checking', '', '03/01/2026', 'Acme', '', '', 'Ready to Assign', '', '$0.00', '$3,100.00', 'Cleared']]);
assert.strictEqual(r.source, 'YNAB');
same(r.rows[0], [day(2026, 3, 5), 'Shell', 'Gas', 'Checking', 'Shell', 'fill up', -41.5, '']);
assert.strictEqual(r.rows[1][6], 3100);

// Rocket Money and Copilot list spending as positive, so signs are flipped; the caller can undo that
const rocket = ['Date', 'Original Date', 'Account Type', 'Account Name', 'Account Number', 'Institution Name', 'Name', 'Custom Name', 'Amount', 'Description', 'Category', 'Note', 'Ignored From', 'Tax Deductible'];
r = g.convertRows(rocket, [['2026-03-05', '2026-03-05', 'Credit', 'Visa', '1', 'Chase', 'Shell', '', 41.5, 'SHELL OIL', 'Auto & Transport', '', '', '']]);
assert.strictEqual(r.source, 'Rocket Money');
same(r.rows[0], [day(2026, 3, 5), 'Shell', 'Auto & Transport', 'Visa', 'SHELL OIL', '', -41.5, '']);
assert.strictEqual(g.convertRows(rocket, [['2026-03-05', '', '', 'Visa', '', '', 'Shell', '', 41.5, '', '', '', '', '']], false).rows[0][6], 41.5);
r = g.convertRows(['date', 'name', 'amount', 'status', 'category', 'parent category', 'excluded', 'tags', 'type', 'account', 'account mask', 'note', 'recurring'],
  [['2026-03-05', 'Shell', '41.50', 'posted', 'Gas', 'Car', 'false', '', 'regular', 'Visa', '1234', '', '']]);
assert.strictEqual(r.source, 'Copilot');
assert.strictEqual(r.rows[0][6], -41.5);
assert.strictEqual(g.detectSource(['account', 'state', 'postedOn', 'payee', 'usage', 'category', 'tags', 'notes', 'amount']), 'Quicken Simplifi');
assert.strictEqual(g.detectSource(['Date', 'Description', 'Category', 'Amount', 'Account', 'Account #', 'Institution', 'Full Description']), 'Tiller');

// a plain bank file: debit and credit columns, a bad row is skipped
r = g.convertRows(['Posted Date', 'Description', 'Debit', 'Credit'], [['3/5/26', 'SHELL OIL', '41.50', ''], ['3/1/2026', 'PAYROLL', '', '3100'], ['pending', 'x', '', '']]);
assert.strictEqual(r.source, 'Other');
assert.strictEqual(r.skipped, 1);
same(r.rows.map(x => [x[0], x[1], x[6]]), [[day(2026, 3, 5), 'SHELL OIL', -41.5], [day(2026, 3, 1), 'PAYROLL', 3100]]);
assert.strictEqual(g.toAmount('(45.00)'), -45);
assert.strictEqual(g.toAmount(''), null);

// the same transaction read back from a sheet (a Date and a number) has the same key as the freshly converted one
assert.strictEqual(g.rowKey([day(2026, 3, 5), 'Shell ', 'Gas', 'Visa', '', '', -41.5, '']), g.rowKey(['2026-03-05', 'Shell', 'Other', 'Visa', 'x', 'y', '-41.50', '']));

// recurring: charged in enough different months, not counted categories left out, biggest first
const rows = [];
for (let mo = 1; mo <= 6; mo++) {
  rows.push([day(2026, mo, 3), 'Netflix', 'Entertainment', 'Visa', '', '', -15, '']);
  rows.push([day(2026, mo, 1), 'Mortgage Co', 'Mortgage', 'Checking', '', '', -2400, '']);
  rows.push([day(2026, mo, 9), 'Visa Payment', 'Credit Card Payment', 'Checking', '', '', -900, '']);
  rows.push([day(2026, mo, 15), 'Acme', 'Paychecks', 'Checking', '', '', 3100, '']);
  for (let k = 0; k < 4; k++) rows.push([day(2026, mo, 5 + k), 'Grocer', 'Groceries', 'Visa', '', '', -60 - 10 * k, '']);     // a shop, not a bill
  rows.push([day(2026, mo, 20), 'Odd Jobs', 'Home', 'Visa', '', '', mo === 3 ? -2000 : -40, '']);                               // too uneven to be a bill
}
rows.push([day(2026, 2, 2), 'Dentist', 'Dentist', 'Visa', '', '', -200, '']);
same(g.recurringFrom(rows, ['Credit Card Payment'], 4), ['Mortgage Co', 'Netflix']);

// number formats: only dollar formats change, and the ▲▼ difference format is left alone
assert.strictEqual(g.dollarFormat('"$"#,##0;-"$"#,##0', true), '"$"#,##0.00;-"$"#,##0.00');
assert.strictEqual(g.dollarFormat('"$"#,##0.00;-"$"#,##0.00', false), '"$"#,##0;-"$"#,##0');
assert.strictEqual(g.dollarFormat('"$"#,##0.00', true), '"$"#,##0.00');
assert.strictEqual(g.dollarFormat('0%', true), '0%');
assert.strictEqual(g.dollarFormat('"▲ $"#,##0;"▼ $"#,##0;"–"', true), '"▲ $"#,##0;"▼ $"#,##0;"–"');
console.log(JSON.stringify(g.CONFIG));
