PRAGMA foreign_keys=OFF;--> statement-breakpoint
CREATE TABLE `__new_stock_moves` (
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
--> statement-breakpoint
INSERT INTO `__new_stock_moves`("id", "date", "variety_id", "qty", "kind", "note", "expense_id", "created_at") SELECT "id", "date", "variety_id", "qty", "kind", "note", "expense_id", "created_at" FROM `stock_moves`;--> statement-breakpoint
DROP TABLE `stock_moves`;--> statement-breakpoint
ALTER TABLE `__new_stock_moves` RENAME TO `stock_moves`;--> statement-breakpoint
PRAGMA foreign_keys=ON;