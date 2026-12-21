CREATE TABLE IF NOT EXISTS "d1_migrations"(
		id         INTEGER PRIMARY KEY AUTOINCREMENT,
		name       TEXT UNIQUE,
		applied_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP NOT NULL
);
CREATE TABLE `customers` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`name` text NOT NULL,
	`phone` text DEFAULT '' NOT NULL,
	`address` text DEFAULT '' NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL,
	`updated_at` text DEFAULT (datetime('now')) NOT NULL
);
CREATE TABLE `expense_payments` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`expense_id` integer NOT NULL,
	`date` text NOT NULL,
	`amount` integer NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL,
	FOREIGN KEY (`expense_id`) REFERENCES `expenses`(`id`) ON UPDATE no action ON DELETE cascade
);
CREATE TABLE `expenses` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`category` text NOT NULL,
	`date` text NOT NULL,
	`item` text NOT NULL,
	`qty` real,
	`unit` text DEFAULT '' NOT NULL,
	`price` integer,
	`total` integer NOT NULL,
	`vendor` text DEFAULT '' NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL,
	`updated_at` text DEFAULT (datetime('now')) NOT NULL
, `vendor_id` integer);
CREATE TABLE `family_ledger` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`date` text NOT NULL,
	`kind` text NOT NULL,
	`item` text DEFAULT '' NOT NULL,
	`qty` real,
	`unit` text DEFAULT '' NOT NULL,
	`price` integer,
	`amount` integer NOT NULL,
	`method` text DEFAULT '' NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL
, `customer_id` integer REFERENCES customers(id));
CREATE TABLE `order_items` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`order_id` integer NOT NULL,
	`variety_id` integer NOT NULL,
	`qty` real NOT NULL,
	`unit` text NOT NULL,
	`price` integer NOT NULL,
	FOREIGN KEY (`order_id`) REFERENCES `orders`(`id`) ON UPDATE no action ON DELETE cascade,
	FOREIGN KEY (`variety_id`) REFERENCES `varieties`(`id`) ON UPDATE no action ON DELETE no action
);
CREATE TABLE `orders` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`status` text NOT NULL,
	`customer_id` integer,
	`ship_name` text DEFAULT '' NOT NULL,
	`ship_phone` text DEFAULT '' NOT NULL,
	`ship_address` text DEFAULT '' NOT NULL,
	`order_date` text NOT NULL,
	`delivery_date` text NOT NULL,
	`discount` integer DEFAULT 0 NOT NULL,
	`delivery_method` text DEFAULT 'ship' NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`cancelled_at` text,
	`cancel_reason` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL,
	`updated_at` text DEFAULT (datetime('now')) NOT NULL,
	FOREIGN KEY (`customer_id`) REFERENCES `customers`(`id`) ON UPDATE no action ON DELETE no action
);
CREATE TABLE `payments` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`order_id` integer NOT NULL,
	`date` text NOT NULL,
	`amount` integer NOT NULL,
	`method` text DEFAULT 'cash' NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL,
	FOREIGN KEY (`order_id`) REFERENCES `orders`(`id`) ON UPDATE no action ON DELETE cascade
);
CREATE TABLE `settings` (
	`key` text PRIMARY KEY NOT NULL,
	`value` text NOT NULL
);
CREATE TABLE `varieties` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`name` text NOT NULL,
	`unit` text DEFAULT 'Thiên' NOT NULL,
	`default_price` integer DEFAULT 0 NOT NULL,
	`active` integer DEFAULT true NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL,
	`updated_at` text DEFAULT (datetime('now')) NOT NULL
);
CREATE TABLE IF NOT EXISTS "stock_moves" (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`date` text NOT NULL,
	`variety_id` integer NOT NULL,
	`qty` real NOT NULL,
	`kind` text NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`expense_id` integer,
	`created_at` text DEFAULT (datetime('now')) NOT NULL,
	FOREIGN KEY (`variety_id`) REFERENCES `varieties`(`id`) ON UPDATE no action ON DELETE no action
);
CREATE TABLE `vendors` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`name` text NOT NULL,
	`phone` text DEFAULT '' NOT NULL,
	`address` text DEFAULT '' NOT NULL,
	`bank_account` text DEFAULT '' NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL
);
CREATE TABLE `vendor_payments` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`vendor_id` integer NOT NULL,
	`date` text NOT NULL,
	`amount` integer NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL
);
PRAGMA defer_foreign_keys=TRUE;
INSERT INTO "d1_migrations" ("id","name","applied_at") VALUES(1,'0000_init.sql','2026-10-16 05:44:52');
INSERT INTO "d1_migrations" ("id","name","applied_at") VALUES(2,'0001_seed.sql','2026-10-16 05:44:52');
INSERT INTO "d1_migrations" ("id","name","applied_at") VALUES(3,'0002_ledger_customer.sql','2026-10-16 10:22:17');
INSERT INTO "d1_migrations" ("id","name","applied_at") VALUES(4,'0003_ledger_to_bame.sql','2026-10-16 10:22:18');
INSERT INTO "d1_migrations" ("id","name","applied_at") VALUES(5,'0004_stock_expense.sql','2026-10-16 12:17:45');
INSERT INTO "d1_migrations" ("id","name","applied_at") VALUES(6,'0005_stock_expense_no_fk.sql','2026-10-16 12:48:19');
INSERT INTO "d1_migrations" ("id","name","applied_at") VALUES(7,'0006_vendors.sql','2026-11-03 03:45:59');
INSERT INTO "d1_migrations" ("id","name","applied_at") VALUES(8,'0007_vendor_payments.sql','2026-11-03 08:07:57');
INSERT INTO "customers" ("id","name","phone","address","note","created_at","updated_at") VALUES(1,'Nghĩa Trí','','','','2026-10-28 10:14:25','2026-10-28 10:14:25');
INSERT INTO "customers" ("id","name","phone","address","note","created_at","updated_at") VALUES(2,'Bố Mẹ','','','','2026-10-28 13:55:35','2026-10-28 13:55:41');
INSERT INTO "customers" ("id","name","phone","address","note","created_at","updated_at") VALUES(3,'Thành Quỳnh','','','','2026-10-28 13:56:19','2026-10-28 13:56:34');
INSERT INTO "customers" ("id","name","phone","address","note","created_at","updated_at") VALUES(4,'Dì Đào','0916481013','Gần Trai Xin','','2026-11-03 03:09:26','2026-11-03 03:09:26');
INSERT INTO "customers" ("id","name","phone","address","note","created_at","updated_at") VALUES(6,'Trường','','','Nợ (27/11/2026)','2026-11-05 11:30:29','2026-12-04 10:49:30');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(6,4,'2026-10-15',11377500,'','2026-10-28 09:48:14');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(7,5,'2026-10-19',5985000,'','2026-10-28 09:48:41');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(8,6,'2026-10-27',6382500,'','2026-10-28 09:49:10');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(9,7,'2026-10-15',480000,'','2026-10-28 09:50:48');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(10,8,'2026-10-16',360000,'','2026-10-28 09:51:05');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(11,9,'2026-10-28',280000,'','2026-10-28 09:51:30');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(12,10,'2026-10-23',480000,'','2026-10-28 09:51:50');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(13,11,'2026-10-27',440000,'','2026-10-28 09:52:30');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(14,12,'2026-10-06',10312500,'','2026-10-28 10:17:07');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(15,13,'2026-11-01',830000,'','2026-11-02 12:40:12');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(20,18,'2026-11-03',10215000,'','2026-11-03 07:56:55');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(22,19,'2026-11-03',520000,'','2026-11-03 11:27:39');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(23,20,'2026-11-03',80000,'','2026-11-03 11:28:03');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(24,21,'2026-11-03',100000,'','2026-11-03 11:28:21');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(25,22,'2026-11-04',3330000,'','2026-11-04 04:26:12');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(29,16,'2026-11-06',19800000,'','2026-11-06 08:49:23');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(30,23,'2026-11-08',3250000,'','2026-11-08 10:53:17');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(31,24,'2026-11-08',3500000,'','2026-11-08 10:53:48');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(32,25,'2026-11-08',6975000,'','2026-11-08 10:55:04');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(33,28,'2026-11-11',600000,'','2026-11-11 16:31:56');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(34,29,'2026-11-12',440000,'','2026-11-12 03:25:19');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(35,30,'2026-11-12',80000,'','2026-11-12 03:36:28');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(36,31,'2026-11-12',280000,'','2026-11-12 07:34:39');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(37,32,'2026-11-14',930000,'','2026-11-14 12:45:41');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(38,33,'2026-11-14',5460000,'','2026-11-14 12:46:19');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(39,34,'2026-11-14',390000,'','2026-11-14 12:55:50');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(40,35,'2026-11-14',305000,'','2026-11-14 13:00:47');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(41,36,'2026-11-14',1620000,'','2026-11-14 13:22:43');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(42,37,'2026-11-15',400000,'','2026-11-15 09:27:59');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(43,38,'2026-11-19',480000,'','2026-11-20 08:28:23');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(44,39,'2026-11-20',1000000,'','2026-11-20 08:28:57');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(45,40,'2026-11-21',4755000,'','2026-11-21 11:48:59');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(46,41,'2026-11-23',4500000,'','2026-11-23 11:17:24');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(47,42,'2026-11-24',480000,'','2026-11-24 08:30:12');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(48,43,'2026-11-25',4275000,'','2026-11-25 10:45:55');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(49,27,'2026-11-27',15300000,'','2026-11-27 10:40:23');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(50,45,'2026-11-29',2610000,'','2026-11-29 09:20:06');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(51,46,'2026-12-03',4790000,'','2026-12-04 10:40:07');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(52,47,'2026-12-04',5887500,'','2026-12-04 10:40:49');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(53,48,'2026-12-04',1100000,'','2026-12-04 10:43:32');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(54,49,'2026-12-09',1890000,'','2026-12-09 03:11:34');
INSERT INTO "expense_payments" ("id","expense_id","date","amount","note","created_at") VALUES(55,50,'2026-12-21',11595000,'','2026-12-21 12:57:42');
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(4,'labor','2026-10-15','Công cắm vỉ',1517,'Vỉ',7500,11377500,'','','2026-10-28 09:48:14','2026-10-28 09:48:14',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(5,'labor','2026-10-19','Công cắm vỉ',798,'Vỉ',7500,5985000,'','','2026-10-28 09:48:41','2026-10-28 09:48:41',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(6,'labor','2026-10-27','Công cắm vỉ',851,'Vỉ',7500,6382500,'','','2026-10-28 09:49:10','2026-10-28 09:49:10',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(7,'contractor','2026-10-15','Dọn vỉ',NULL,'',NULL,480000,'','','2026-10-28 09:50:48','2026-10-28 09:50:48',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(8,'contractor','2026-10-16','Dọn vỉ',NULL,'',NULL,360000,'','','2026-10-28 09:51:05','2026-10-28 09:51:05',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(9,'contractor','2026-10-22','Dọn vỉ',NULL,'',NULL,280000,'','','2026-10-28 09:51:27','2026-10-28 09:51:27',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(10,'contractor','2026-10-23','Dọn vỉ',NULL,'',NULL,480000,'','','2026-10-28 09:51:50','2026-10-28 09:51:50',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(11,'contractor','2026-10-27','Dọn vỉ',NULL,'',NULL,440000,'','','2026-10-28 09:52:30','2026-10-28 09:52:30',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(12,'labor','2026-10-06','Công cắm vỉ',1375,'Vỉ',7500,10312500,'','','2026-10-28 10:17:07','2026-10-28 10:17:07',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(13,'contractor','2026-11-01','Dọn vỉ',NULL,'',NULL,830000,'','Nhân Duy Cu','2026-11-02 12:40:12','2026-11-03 11:28:36',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(16,'purchase','2026-11-03','Makoto',110,'Thiên',180000,19800000,'','','2026-11-03 04:34:51','2026-11-03 04:34:51',1);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(18,'labor','2026-11-03','Công cắm vỉ',1362,'Vỉ',7500,10215000,'','716 vỉ cây con để bán cho khách , 616 vỉ cây mô mẹ để trồng','2026-11-03 07:56:55','2026-11-03 07:57:34',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(19,'contractor','2026-11-03','Gỡ vỉ',NULL,'',NULL,520000,'','Phượng','2026-11-03 11:27:39','2026-11-03 11:27:39',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(20,'contractor','2026-11-03','Dọn vỉ',NULL,'',NULL,80000,'','Quốc 2 tiếng','2026-11-03 11:28:03','2026-11-03 11:28:03',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(21,'contractor','2026-11-03','Giao Giống',NULL,'',NULL,100000,'','Cu','2026-11-03 11:28:21','2026-11-03 11:28:21',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(22,'supply','2026-11-04','Mua vỉ của Dì Đào',555,'Vỉ',6000,3330000,'','Bớt 30k','2026-11-04 04:26:11','2026-11-04 04:31:57',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(23,'contractor','2026-11-08','Dọn vỉ + gỡ vỉ + dọn vườn 2 ngày',NULL,'',NULL,3250000,'','','2026-11-08 10:53:17','2026-11-08 10:53:17',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(24,'supply','2026-11-08','Phân Dê',50000,'Bao',70,3500000,'','','2026-11-08 10:53:48','2026-11-08 10:53:48',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(25,'labor','2026-11-08','Công cắm vỉ',930,'Vỉ',7500,6975000,'','','2026-11-08 10:55:04','2026-11-08 13:34:43',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(27,'purchase','2026-11-11','Makoto',85,'Thiên',180000,15300000,'','','2026-11-11 03:41:45','2026-11-11 03:41:45',1);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(28,'contractor','2026-11-11','Vào vỉ',NULL,'',NULL,600000,'','Vào vỉ từ 5h30 tới 10h30 (3 bạn)','2026-11-11 16:31:56','2026-11-11 16:31:56',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(29,'contractor','2026-11-12','Làm vườn',NULL,'',NULL,440000,'','','2026-11-12 03:25:19','2026-11-12 03:25:19',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(30,'supply','2026-11-12','Cao su non',20,'Cái',4000,80000,'','','2026-11-12 03:36:27','2026-11-12 03:36:27',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(31,'supply','2026-11-12','Mua ống sửa van điện ở nhà',1,'VNĐ',280000,280000,'','','2026-11-12 07:34:39','2026-11-12 07:34:39',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(32,'contractor','2026-11-14','Làm vườn',NULL,'',NULL,930000,'','','2026-11-14 12:45:41','2026-11-14 12:45:41',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(33,'labor','2026-11-14','Công cắm vỉ',728,'Vỉ',7500,5460000,'','Lô giống của Trường','2026-11-14 12:46:19','2026-11-27 10:44:45',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(34,'supply','2026-11-14','Béc quay vườn giâm',30,'Cái',13000,390000,'','','2026-11-14 12:55:49','2026-11-14 12:55:49',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(35,'supply','2026-11-14','Van an toàn',1,'Cái',305000,305000,'','','2026-11-14 13:00:47','2026-11-14 13:00:47',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(36,'supply','2026-11-14','Van giảm áp',1,'Cái',1620000,1620000,'','','2026-11-14 13:22:43','2026-11-14 13:22:43',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(37,'contractor','2026-11-15','Dọn Vườn',NULL,'',NULL,400000,'','','2026-11-15 09:27:59','2026-11-15 09:27:59',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(38,'contractor','2026-11-19','Dọn vỉ',NULL,'',NULL,480000,'','','2026-11-20 08:28:23','2026-11-20 08:28:23',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(39,'supply','2026-11-20','Tiền công trồng',1,'VNĐ',1000000,1000000,'','','2026-11-20 08:28:56','2026-11-20 08:28:56',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(40,'labor','2026-11-21','Công cắm vỉ',634,'Vỉ',7500,4755000,'','','2026-11-21 11:48:59','2026-11-29 09:18:48',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(41,'supply','2026-11-23','Sửa nhà kính',1,'VNĐ',4500000,4500000,'','','2026-11-23 11:17:24','2026-11-23 11:17:24',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(42,'contractor','2026-11-24','Dọn vỉ',NULL,'',NULL,480000,'','','2026-11-24 08:30:12','2026-11-24 08:30:12',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(43,'labor','2026-11-25','Công cắm vỉ',570,'Vỉ',7500,4275000,'','','2026-11-25 10:45:55','2026-11-25 10:45:55',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(45,'purchase','2026-11-29','Makoto',14.5,'Thiên',180000,2610000,'','','2026-11-29 09:20:00','2026-11-29 09:20:00',1);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(46,'labor','2026-12-03','Công cắm vỉ',958,'Vỉ',5000,4790000,'','Lấy giống bên Phạm Nguyên để lo giống cho thành quỳnh','2026-12-04 10:40:07','2026-12-04 10:40:07',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(47,'labor','2026-12-04','Công cắm vỉ',785,'Vỉ',7500,5887500,'','Giống Thành Quỳnh','2026-12-04 10:40:49','2026-12-04 10:40:49',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(48,'contractor','2026-12-04','Dọn vỉ',NULL,'',NULL,1100000,'','','2026-12-04 10:43:32','2026-12-04 10:43:32',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(49,'labor','2026-12-09','Công cắm vỉ',252,'Vỉ',7500,1890000,'','','2026-12-09 03:11:34','2026-12-09 03:11:34',NULL);
INSERT INTO "expenses" ("id","category","date","item","qty","unit","price","total","vendor","note","created_at","updated_at","vendor_id") VALUES(50,'labor','2026-12-21','Công cắm vỉ',1546,'Vỉ',7500,11595000,'','Giống của Bố Mẹ','2026-12-21 12:57:42','2026-12-21 12:57:42',NULL);
INSERT INTO "family_ledger" ("id","date","kind","item","qty","unit","price","amount","method","note","created_at","customer_id") VALUES(1,'2026-10-28','lend','Nợ cũ',NULL,'',NULL,361539000,'','','2026-10-28 13:55:35',2);
INSERT INTO "family_ledger" ("id","date","kind","item","qty","unit","price","amount","method","note","created_at","customer_id") VALUES(2,'2026-10-28','lend','Nợ cũ',NULL,'',NULL,101050000,'','','2026-10-28 13:56:19',3);
INSERT INTO "family_ledger" ("id","date","kind","item","qty","unit","price","amount","method","note","created_at","customer_id") VALUES(3,'2026-10-29','repay','Thu nợ',NULL,'',NULL,101050000,'','','2026-10-29 04:20:26',3);
INSERT INTO "family_ledger" ("id","date","kind","item","qty","unit","price","amount","method","note","created_at","customer_id") VALUES(4,'2026-11-05','lend','Nợ cũ',NULL,'',NULL,5000000,'','','2026-11-05 11:30:29',6);
INSERT INTO "family_ledger" ("id","date","kind","item","qty","unit","price","amount","method","note","created_at","customer_id") VALUES(9,'2026-11-12','repay','Thu nợ',NULL,'',NULL,24000000,'','','2026-11-12 11:33:49',2);
INSERT INTO "family_ledger" ("id","date","kind","item","qty","unit","price","amount","method","note","created_at","customer_id") VALUES(10,'2026-12-04','lend','Mẹ mượn 30 tr đóng bảo hiểm, tiền thay bạt nhà kính 13 tr, tiền điện 03/12 ( 14,100.000',NULL,'',NULL,58100000,'','','2026-12-04 10:48:40',2);
INSERT INTO "family_ledger" ("id","date","kind","item","qty","unit","price","amount","method","note","created_at","customer_id") VALUES(11,'2026-12-06','repay','Thu nợ',NULL,'',NULL,150000000,'','Tiền xe','2026-12-06 05:19:06',2);
INSERT INTO "family_ledger" ("id","date","kind","item","qty","unit","price","amount","method","note","created_at","customer_id") VALUES(12,'2026-12-06','lend','330tr tiền phân',NULL,'',NULL,330000,'','','2026-12-06 05:19:31',2);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(1,1,1,275,'Thiên',200000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(16,8,1,158,'Thiên',200000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(22,11,1,377,'Thiên',190000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(25,2,1,296,'Thiên',180000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(26,4,5,1,'VNĐ',12786000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(27,7,4,1,'VNĐ',10000000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(28,12,7,4,'Gói',160000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(29,13,1,280,'Thiên',180000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(30,14,1,114.5,'Thiên',190000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(31,15,1,165,'Thiên',190000);
INSERT INTO "order_items" ("id","order_id","variety_id","qty","unit","price") VALUES(32,16,1,350,'Thiên',190000);
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(1,'delivered',1,'Nghĩa Trí','','','2026-10-21','2026-10-21',0,'ship','',NULL,'','2026-10-28 10:14:25','2026-10-28 10:14:25');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(2,'delivered',2,'Bố Mẹ','','','2026-11-02','2026-11-02',0,'ship','',NULL,'','2026-11-02 12:39:07','2026-11-12 09:45:32');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(4,'delivered',2,'Bố Mẹ','','','2026-11-02','2026-11-02',0,'ship','',NULL,'','2026-11-02 15:57:49','2026-11-12 09:45:55');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(7,'delivered',2,'Bố Mẹ','','','2026-11-02','2026-11-02',0,'ship','',NULL,'','2026-11-02 16:00:05','2026-11-12 09:46:32');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(8,'delivered',4,'Dì Đào','0916481013','Gần Trai Xin','2026-11-03','2026-11-03',0,'ship','Trừ 3tr3 tiền vỉ',NULL,'','2026-11-03 03:09:26','2026-11-04 06:52:34');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(11,'delivered',3,'Thành Quỳnh','','','2026-11-03','2026-11-08',0,'ship','',NULL,'','2026-11-03 07:12:17','2026-11-11 03:42:47');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(12,'delivered',2,'Bố Mẹ','','','2026-11-02','2026-11-02',0,'ship','',NULL,'','2026-11-03 10:46:30','2026-11-12 09:46:54');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(13,'delivered',2,'Bố Mẹ','','','2026-11-08','2026-11-25',0,'ship','',NULL,'','2026-11-08 13:35:12','2026-11-25 10:47:01');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(14,'delivered',6,'Trường','','','2026-11-29','2026-11-29',0,'ship','',NULL,'','2026-11-29 09:21:07','2026-11-29 09:21:07');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(15,'delivered',3,'Thành Quỳnh','','','2026-12-16','2026-12-16',0,'ship','',NULL,'','2026-12-18 02:26:11','2026-12-18 02:26:11');
INSERT INTO "orders" ("id","status","customer_id","ship_name","ship_phone","ship_address","order_date","delivery_date","discount","delivery_method","note","cancelled_at","cancel_reason","created_at","updated_at") VALUES(16,'delivered',3,'Thành Quỳnh','','','2026-12-21','2026-12-21',0,'ship','',NULL,'','2026-12-21 12:56:43','2026-12-21 12:56:43');
INSERT INTO "payments" ("id","order_id","date","amount","method","note","created_at") VALUES(1,1,'2026-10-28',55000000,'transfer','','2026-10-28 10:20:18');
INSERT INTO "payments" ("id","order_id","date","amount","method","note","created_at") VALUES(3,8,'2026-11-04',25000000,'transfer','','2026-11-04 04:37:13');
INSERT INTO "payments" ("id","order_id","date","amount","method","note","created_at") VALUES(4,8,'2026-11-04',3300000,'transfer','','2026-11-04 06:52:07');
INSERT INTO "payments" ("id","order_id","date","amount","method","note","created_at") VALUES(5,8,'2026-11-10',3300000,'transfer','','2026-11-10 02:23:47');
INSERT INTO "payments" ("id","order_id","date","amount","method","note","created_at") VALUES(14,11,'2026-12-04',30000000,'cash','Thu nợ','2026-12-04 10:44:57');
INSERT INTO "payments" ("id","order_id","date","amount","method","note","created_at") VALUES(15,11,'2026-12-09',30000000,'cash','Thu nợ','2026-12-18 02:24:59');
INSERT INTO "payments" ("id","order_id","date","amount","method","note","created_at") VALUES(16,16,'2026-12-21',50000000,'transfer','Thanh toán khi giao','2026-12-21 12:56:43');
INSERT INTO "settings" ("key","value") VALUES('farm_name','Hồng Phúc Farm – Vườn Ươm Cúc Makoto');
INSERT INTO "settings" ("key","value") VALUES('farm_phone','0975805211');
INSERT INTO "settings" ("key","value") VALUES('farm_address','Ka Đô - Lâm Đồng');
INSERT INTO "settings" ("key","value") VALUES('bank_name','Vietcombank');
INSERT INTO "settings" ("key","value") VALUES('bank_code','VCB');
INSERT INTO "settings" ("key","value") VALUES('bank_account','0561000622321');
INSERT INTO "settings" ("key","value") VALUES('bank_holder','HOA HONG PHUC');
INSERT INTO "settings" ("key","value") VALUES('thank_you','Cảm ơn quý khách đã tin tưởng và ủng hộ!');
INSERT INTO "varieties" ("id","name","unit","default_price","active","created_at","updated_at") VALUES(1,'Makoto','Thiên',190000,1,'2026-10-16 05:44:52','2026-10-16 05:44:52');
INSERT INTO "varieties" ("id","name","unit","default_price","active","created_at","updated_at") VALUES(4,'Tiền Mượn','VNĐ',0,1,'2026-11-02 15:55:18','2026-11-02 15:55:50');
INSERT INTO "varieties" ("id","name","unit","default_price","active","created_at","updated_at") VALUES(5,'Tiền Điện','VNĐ',0,1,'2026-11-02 15:55:22','2026-11-02 15:55:22');
INSERT INTO "varieties" ("id","name","unit","default_price","active","created_at","updated_at") VALUES(6,'Nhân Giống Bán','Thiên',0,1,'2026-11-03 07:06:10','2026-11-03 07:06:10');
INSERT INTO "varieties" ("id","name","unit","default_price","active","created_at","updated_at") VALUES(7,'Mua Ala Hồng Liên','Gói',160000,1,'2026-11-03 10:46:00','2026-11-04 02:59:57');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(3,'2026-10-15',1,303.4,'propagate','Cắm vỉ',4,'2026-10-28 09:48:14');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(4,'2026-10-19',1,159.6,'propagate','Cắm vỉ',5,'2026-10-28 09:48:41');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(5,'2026-10-27',1,170.2,'propagate','Cắm vỉ',6,'2026-10-28 09:49:10');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(6,'2026-10-06',1,275,'propagate','Cắm vỉ',12,'2026-10-28 10:17:07');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(7,'2026-11-03',1,110,'import','Lấy từ Cúc Giống Hùng (Bác Chính Quyên)',16,'2026-11-03 04:34:51');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(9,'2026-11-03',1,143.2,'propagate','Cắm vỉ',18,'2026-11-03 07:56:55');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(10,'2026-11-08',1,138.4,'propagate','Cắm vỉ',25,'2026-11-08 10:55:04');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(12,'2026-11-11',1,85,'import','Lấy từ Cúc Giống Hùng (Bác Chính Quyên)',27,'2026-11-11 03:41:45');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(13,'2026-11-14',1,98.8,'propagate','Cắm vỉ',33,'2026-11-14 12:46:19');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(14,'2026-11-21',1,76.8,'propagate','Cắm vỉ',40,'2026-11-21 11:48:59');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(15,'2026-11-25',1,114,'propagate','Cắm vỉ',43,'2026-11-25 10:45:55');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(17,'2026-11-29',1,14.5,'import','Lấy từ Cúc Giống Hùng (Bác Chính Quyên)',45,'2026-11-29 09:20:00');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(18,'2026-12-03',1,191.6,'propagate','Cắm vỉ',46,'2026-12-04 10:40:07');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(19,'2026-12-04',1,157,'propagate','Cắm vỉ',47,'2026-12-04 10:40:49');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(20,'2026-12-09',1,50.4,'propagate','Cắm vỉ',49,'2026-12-09 03:11:34');
INSERT INTO "stock_moves" ("id","date","variety_id","qty","kind","note","expense_id","created_at") VALUES(21,'2026-12-21',1,309.2,'propagate','Cắm vỉ',50,'2026-12-21 12:57:42');
INSERT INTO "vendors" ("id","name","phone","address","bank_account","note","created_at") VALUES(1,'Cúc Giống Hùng (Bác Chính Quyên)','','','','','2026-11-03 04:34:51');
DELETE FROM sqlite_sequence;
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('d1_migrations',8);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('varieties',7);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('expenses',50);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('expense_payments',55);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('stock_moves',21);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('customers',6);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('orders',16);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('order_items',32);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('payments',16);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('family_ledger',12);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('vendors',1);
INSERT INTO "sqlite_sequence" ("name","seq") VALUES('vendor_payments',2);
;
CREATE UNIQUE INDEX `varieties_name_unique` ON `varieties` (`name`)