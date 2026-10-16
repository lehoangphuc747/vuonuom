INSERT INTO expenses (category, date, item, qty, unit, price, total, note) VALUES ('supply', '2026-01-11', 'Xơ dừa', '500', 'Bao', '56000', 28000000, '');
INSERT INTO expense_payments (expense_id, date, amount, note) VALUES ((SELECT max(id) FROM expenses), '2026-01-11', 28000000, 'Chuyển từ Excel');
INSERT INTO expenses (category, date, item, qty, unit, price, total, note) VALUES ('supply', '2026-01-13', 'Mô mẹ Makoto', '60', 'Thiên', '1100000', 66000000, '');
INSERT INTO expense_payments (expense_id, date, amount, note) VALUES ((SELECT max(id) FROM expenses), '2026-01-13', 66000000, 'Chuyển từ Excel');
INSERT INTO expenses (category, date, item, qty, unit, price, total, note) VALUES ('supply', '2026-02-12', 'Thùng + Băng keo', NULL, '', NULL, 1380000, '');
INSERT INTO expense_payments (expense_id, date, amount, note) VALUES ((SELECT max(id) FROM expenses), '2026-02-12', 1380000, 'Chuyển từ Excel');
