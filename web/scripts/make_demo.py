"""Sinh dữ liệu demo (xóa dữ liệu thử, giữ settings, loại giống, vật tư từ Excel).

Chạy: python scripts/make_demo.py > scripts/demo.sql
      npx wrangler d1 execute vuonuom --local --file=scripts/demo.sql
KHÔNG chạy với --remote khi đã có dữ liệu thật.
"""
import datetime as dt
import random
import sys

random.seed(7)
TODAY = dt.date(2026, 10, 16)
q = lambda v: "NULL" if v is None else "'" + str(v).replace("'", "''") + "'"
d = lambda n: (TODAY + dt.timedelta(days=n)).isoformat()
out = [
    "DELETE FROM payments;", "DELETE FROM order_items;", "DELETE FROM orders;", "DELETE FROM family_ledger;",
    "DELETE FROM customers;", "DELETE FROM stock_moves;",
    "DELETE FROM sqlite_sequence WHERE name IN ('payments','order_items','orders','family_ledger','customers','stock_moves');",
    "DELETE FROM expense_payments WHERE expense_id IN (SELECT id FROM expenses WHERE category <> 'supply');",
    "DELETE FROM expenses WHERE category <> 'supply';",
    "INSERT OR IGNORE INTO varieties (name, unit, default_price) VALUES ('Cúc pha lê', 'Thiên', 220000), ('Cúc vàng Đà Lạt', 'Thiên', 170000);",
]
V = {"Makoto": 190000, "Cúc pha lê": 220000, "Cúc vàng Đà Lạt": 170000}
vid = lambda n: f"(SELECT id FROM varieties WHERE name = {q(n)})"

customers = [
    ("Anh Ba Hùng", "0905123456", "Ka Đô, Đơn Dương"), ("Chị Tư Lan", "0918234567", "Lạc Dương"),
    ("Chú Năm Phát", "0987345678", "Đức Trọng"), ("Cô Sáu Hoa", "0933456789", "Trại Mát, Đà Lạt"),
    ("Anh Bảy Tài", "0976567890", "Ka Đô, Đơn Dương"), ("HTX Hoa Thái Phiên", "0263382211", "Phường 12, Đà Lạt"),
    ("Vườn hoa Minh Tâm", "0909111222", "Xuân Thọ, Đà Lạt"), ("Chị Hai Mai", "0944222333", "Đơn Dương"),
    ("Ba mẹ", "", "Đơn Dương"),
]
for n, p, a in customers:
    out.append(f"INSERT INTO customers (name, phone, address) VALUES ({q(n)}, {q(p)}, {q(a)});")
cid = lambda n: f"(SELECT id FROM customers WHERE name = {q(n)})"

# Kho: nhập giống theo tháng (cắm vỉ nay nằm ở chi phí 'labor' bên dưới)
for m in range(1, 11):
    for name in V:
        out.append(f"INSERT INTO stock_moves (date, variety_id, qty, kind, note) VALUES ('2026-{m:02d}-02', {vid(name)}, {random.choice([80, 100, 120])}, 'import', 'Nhập giống đợt tháng {m}');")
out.append(f"INSERT INTO stock_moves (date, variety_id, qty, kind, note) VALUES ('2026-01-05', {vid('Makoto')}, 300, 'import', 'Mua giống đầu vụ');")
out.append(f"INSERT INTO stock_moves (date, variety_id, qty, kind, note) VALUES ('2026-09-30', {vid('Cúc pha lê')}, -12, 'adjust', 'Kiểm kê: hư do mưa');")


def order(status, cname, day, items, pays, discount_pct=0, method="ship", note=""):
    c = next((x for x in customers if x[0] == cname), None)
    gross = sum(round(qty * V[v]) for v, qty in items)
    disc = round(gross * discount_pct / 100)
    out.append(
        "INSERT INTO orders (status, customer_id, ship_name, ship_phone, ship_address, order_date, delivery_date, discount, delivery_method, note) VALUES "
        f"({q(status)}, {cid(cname) if c else 'NULL'}, {q(c[0] if c else '')}, {q(c[1] if c else '')}, {q(c[2] if c else '')}, "
        f"{q(d(day - 7 if status == 'preorder' else day))}, {q(d(day))}, {disc}, {q(method)}, {q(note)});"
    )
    oid = "(SELECT max(id) FROM orders)"
    for v, qty in items:
        out.append(f"INSERT INTO order_items (order_id, variety_id, qty, unit, price) VALUES ({oid}, {vid(v)}, {qty}, 'Thiên', {V[v]});")
    payable = gross - disc
    for off, frac, how, pnote in pays:
        out.append(f"INSERT INTO payments (order_id, date, amount, method, note) VALUES ({oid}, {q(d(day + off))}, {round(payable * frac / 1000) * 1000 if frac < 1 else payable}, {q(how)}, {q(pnote)});")


names = [c[0] for c in customers]
for i in range(26):
    day = -random.randint(3, 280)
    cname = random.choice(names + [None])
    items = [(v, random.choice([5, 10, 15, 20, 30])) for v in random.sample(list(V), random.choice([1, 1, 2]))]
    if cname is None:
        order("delivered", None, day, items, [(0, 1, "cash", "Thanh toán khi giao")], method="pickup")
        continue
    plan = random.choice(["full", "full", "half", "none", "two"])
    pays = {"full": [(0, 1, "transfer", "Thanh toán khi giao")], "half": [(0, 0.5, "cash", "Trả trước một nửa")],
            "none": [], "two": [(-5, 0.3, "transfer", "Tiền cọc"), (10, 1, "transfer", "Trả nốt")]}[plan]
    if plan == "two":  # lần 2 trả phần còn lại
        pays = [(-5, 0.3, "transfer", "Tiền cọc")]
    order("delivered", cname, day, items, pays, discount_pct=random.choice([0, 0, 5]))
    if plan == "two" and day + 10 < 0:
        out.append(f"INSERT INTO payments (order_id, date, amount, method, note) SELECT id, {q(d(day + 10))}, "
                   "(SELECT CAST(round(sum(qty*price)) AS INTEGER) FROM order_items WHERE order_id = o.id) - o.discount - "
                   "(SELECT sum(amount) FROM payments WHERE order_id = o.id), 'cash', 'Trả nốt' FROM orders o WHERE id = (SELECT max(id) FROM orders);")

# Đặt trước sắp giao
order("preorder", "HTX Hoa Thái Phiên", 2, [("Makoto", 40), ("Cúc pha lê", 20)], [(-7, 0.3, "transfer", "Tiền cọc")], 5)
order("preorder", "Chị Tư Lan", 5, [("Cúc vàng Đà Lạt", 15)], [(-7, 0.2, "cash", "Tiền cọc")])
order("preorder", "Vườn hoa Minh Tâm", 12, [("Makoto", 25)], [(-7, 0.5, "transfer", "Tiền cọc")])
order("preorder", "Anh Bảy Tài", -1, [("Makoto", 10)], [], note="Khách hẹn lại, chưa lấy")
order("cancelled", "Cô Sáu Hoa", -40, [("Cúc pha lê", 10)], [], note="")
out.append("UPDATE orders SET cancelled_at = " + q(d(-41)) + ", cancel_reason = 'Khách đổi ý' WHERE status = 'cancelled';")

# Chi phí khác
# Công cắm vỉ: qty = số Vỉ, đơn giá theo Vỉ; mỗi dòng kèm 1 phiếu nhập kho
# propagate (cây cắm xong vào kho) trỏ về đúng dòng chi phí qua expense_id.
exp = [
    ("labor", -150, "Công cắm vỉ", 40, "Vỉ", random.randint(1500, 2500), "Tổ chị Hạnh", 1),
    ("labor", -60, "Công cắm vỉ", 35, "Vỉ", random.randint(1500, 2500), "Tổ chị Hạnh", 0.5),
    ("labor", -10, "Công cắm vỉ", 25, "Vỉ", random.randint(1500, 2500), "Anh Lộc", 0),
    ("contractor", -120, "Làm nhà màng 500m²", None, "", None, "Đội anh Quang", 0.7),
    ("contractor", -30, "Lắp hệ thống tưới phun", None, "", None, "Cty Nông Phát", 1),
    ("other", -90, "Tiền điện quý 3", None, "", None, "EVN", 1),
    ("other", -20, "Xăng xe giao hàng", 40, "Lít", 24000, "", 1),
    ("supply", -25, "Phân bón NPK", 10, "Bao", 450000, "Đại lý Tấn Lộc", 0.4),
]
totals = {"Làm nhà màng 500m²": 85000000, "Lắp hệ thống tưới phun": 12500000, "Tiền điện quý 3": 3200000}
for cat, day, item, qty, unit, price, vendor, paid in exp:
    total = totals.get(item) or round(qty * price)
    out.append(f"INSERT INTO expenses (category, date, item, qty, unit, price, total, vendor) VALUES ({q(cat)}, {q(d(day))}, {q(item)}, {q(qty)}, {q(unit)}, {q(price)}, {total}, {q(vendor)});")
    if paid:
        out.append(f"INSERT INTO expense_payments (expense_id, date, amount, note) VALUES ((SELECT max(id) FROM expenses), {q(d(day))}, {round(total * paid)}, '');")
    if cat == "labor":
        out.append(f"INSERT INTO stock_moves (date, variety_id, qty, kind, note, expense_id) VALUES ({q(d(day))}, {vid(random.choice(list(V)))}, {random.randint(10, 30)}, 'propagate', 'Cắm vỉ', (SELECT max(id) FROM expenses));")

# Sổ Ba mẹ
for day, kind, item, amount, method in [(-200, "lend", "Thuốc trừ sâu", 20000000, "Tiền mặt"), (-120, "lend", "Giống Makoto", 8500000, "Chuyển khoản"),
                                        (-90, "collect", "Ba mẹ thu hộ tiền hoa", 6000000, "Tiền mặt"), (-60, "repay", "Ba mẹ trả", 10000000, "Chuyển khoản"),
                                        (-15, "repay", "Ba mẹ trả", 5000000, "Tiền mặt")]:
    out.append(f"INSERT INTO family_ledger (customer_id, date, kind, item, amount, method) VALUES ({cid('Ba mẹ')}, {q(d(day))}, {q(kind)}, {q(item)}, {amount}, {q(method)});")

sys.stdout.reconfigure(encoding="utf-8")
print("\n".join(out))
