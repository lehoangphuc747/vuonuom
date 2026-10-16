INSERT INTO customers (name, phone, address, note)
SELECT 'Ba mẹ', '', '', 'Chuyển từ Sổ Ba mẹ'
WHERE EXISTS (SELECT 1 FROM family_ledger WHERE customer_id IS NULL)
  AND NOT EXISTS (SELECT 1 FROM customers WHERE name = 'Ba mẹ');
--> statement-breakpoint
UPDATE family_ledger SET customer_id = (SELECT id FROM customers WHERE name = 'Ba mẹ' ORDER BY id LIMIT 1) WHERE customer_id IS NULL;
