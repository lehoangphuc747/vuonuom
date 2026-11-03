CREATE TABLE `vendors` (
	`id` integer PRIMARY KEY AUTOINCREMENT NOT NULL,
	`name` text NOT NULL,
	`phone` text DEFAULT '' NOT NULL,
	`address` text DEFAULT '' NOT NULL,
	`bank_account` text DEFAULT '' NOT NULL,
	`note` text DEFAULT '' NOT NULL,
	`created_at` text DEFAULT (datetime('now')) NOT NULL
);
--> statement-breakpoint
ALTER TABLE `expenses` ADD `vendor_id` integer;--> statement-breakpoint
INSERT INTO `vendors` (`name`) SELECT DISTINCT `vendor` FROM `expenses` WHERE `category` = 'purchase' AND `vendor` <> '';--> statement-breakpoint
UPDATE `expenses` SET `vendor_id` = (SELECT `id` FROM `vendors` WHERE `name` = `expenses`.`vendor`) WHERE `category` = 'purchase';
