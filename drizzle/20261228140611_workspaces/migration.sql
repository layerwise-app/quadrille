CREATE TABLE `email_count` (
	`workspace_id` text NOT NULL,
	`day` text NOT NULL,
	`count` integer NOT NULL,
	CONSTRAINT `email_count_pk` PRIMARY KEY(`workspace_id`, `day`),
	CONSTRAINT `fk_email_count_workspace_id_workspace_id_fk` FOREIGN KEY (`workspace_id`) REFERENCES `workspace`(`id`) ON DELETE CASCADE
);
--> statement-breakpoint
CREATE TABLE `folder` (
	`id` text PRIMARY KEY,
	`workspace_id` text NOT NULL,
	`name` text NOT NULL,
	`created_at` integer NOT NULL,
	CONSTRAINT `fk_folder_workspace_id_workspace_id_fk` FOREIGN KEY (`workspace_id`) REFERENCES `workspace`(`id`) ON DELETE CASCADE
);
--> statement-breakpoint
CREATE TABLE `invite` (
	`id` text PRIMARY KEY,
	`workspace_id` text NOT NULL,
	`email` text NOT NULL,
	`role` text NOT NULL,
	`can_approve` integer NOT NULL,
	`token_hash` text NOT NULL UNIQUE,
	`invited_by` text NOT NULL,
	`created_at` integer NOT NULL,
	`expires_at` integer NOT NULL,
	`accepted_at` integer,
	CONSTRAINT `fk_invite_workspace_id_workspace_id_fk` FOREIGN KEY (`workspace_id`) REFERENCES `workspace`(`id`) ON DELETE CASCADE
);
--> statement-breakpoint
CREATE TABLE `link` (
	`token` text PRIMARY KEY,
	`workbook_id` text NOT NULL UNIQUE,
	`can_download` integer NOT NULL,
	`created_by` text NOT NULL,
	`created_at` integer NOT NULL,
	CONSTRAINT `fk_link_workbook_id_workbook_id_fk` FOREIGN KEY (`workbook_id`) REFERENCES `workbook`(`id`) ON DELETE CASCADE
);
--> statement-breakpoint
CREATE TABLE `member` (
	`workspace_id` text NOT NULL,
	`user_id` text NOT NULL,
	`role` text NOT NULL,
	`can_approve` integer NOT NULL,
	`created_at` integer NOT NULL,
	CONSTRAINT `member_pk` PRIMARY KEY(`workspace_id`, `user_id`),
	CONSTRAINT `fk_member_workspace_id_workspace_id_fk` FOREIGN KEY (`workspace_id`) REFERENCES `workspace`(`id`) ON DELETE CASCADE,
	CONSTRAINT `fk_member_user_id_user_id_fk` FOREIGN KEY (`user_id`) REFERENCES `user`(`id`) ON DELETE CASCADE
);
--> statement-breakpoint
CREATE TABLE `stamp` (
	`id` text PRIMARY KEY,
	`workbook_id` text NOT NULL,
	`sheet_id` text NOT NULL,
	`range` text NOT NULL,
	`approver_id` text,
	`approver_name` text NOT NULL,
	`requested_by` text NOT NULL,
	`requested_at` integer NOT NULL,
	`stamped_by` text,
	`stamped_at` integer,
	`fingerprint` text,
	CONSTRAINT `fk_stamp_workbook_id_workbook_id_fk` FOREIGN KEY (`workbook_id`) REFERENCES `workbook`(`id`) ON DELETE CASCADE,
	CONSTRAINT `fk_stamp_approver_id_user_id_fk` FOREIGN KEY (`approver_id`) REFERENCES `user`(`id`) ON DELETE SET NULL
);
--> statement-breakpoint
CREATE TABLE `star` (
	`user_id` text NOT NULL,
	`workbook_id` text NOT NULL,
	CONSTRAINT `star_pk` PRIMARY KEY(`user_id`, `workbook_id`),
	CONSTRAINT `fk_star_user_id_user_id_fk` FOREIGN KEY (`user_id`) REFERENCES `user`(`id`) ON DELETE CASCADE,
	CONSTRAINT `fk_star_workbook_id_workbook_id_fk` FOREIGN KEY (`workbook_id`) REFERENCES `workbook`(`id`) ON DELETE CASCADE
);
--> statement-breakpoint
CREATE TABLE `upload` (
	`id` text PRIMARY KEY,
	`user_id` text NOT NULL,
	`workspace_id` text NOT NULL,
	`workbook_id` text,
	`key` text NOT NULL,
	`size` integer NOT NULL,
	`created_at` integer NOT NULL,
	CONSTRAINT `fk_upload_user_id_user_id_fk` FOREIGN KEY (`user_id`) REFERENCES `user`(`id`) ON DELETE CASCADE,
	CONSTRAINT `fk_upload_workspace_id_workspace_id_fk` FOREIGN KEY (`workspace_id`) REFERENCES `workspace`(`id`) ON DELETE CASCADE
);
--> statement-breakpoint
CREATE TABLE `version` (
	`id` text PRIMARY KEY,
	`workbook_id` text NOT NULL,
	`key` text NOT NULL,
	`size` integer NOT NULL,
	`revision` integer NOT NULL,
	`hour` integer,
	`name` text,
	`saved_by` text NOT NULL,
	`created_at` integer NOT NULL,
	CONSTRAINT `fk_version_workbook_id_workbook_id_fk` FOREIGN KEY (`workbook_id`) REFERENCES `workbook`(`id`) ON DELETE CASCADE
);
--> statement-breakpoint
CREATE TABLE `workbook` (
	`id` text PRIMARY KEY,
	`workspace_id` text NOT NULL,
	`folder_id` text,
	`name` text NOT NULL,
	`owner_id` text,
	`key` text NOT NULL,
	`original_key` text,
	`size` integer NOT NULL,
	`revision` integer NOT NULL,
	`created_at` integer NOT NULL,
	`updated_at` integer NOT NULL,
	`updated_by` text NOT NULL,
	`trashed_at` integer,
	`pen_user_id` text,
	`pen_name` text,
	`pen_token` text,
	`pen_until` integer,
	`ask_user_id` text,
	`ask_name` text,
	`ask_at` integer,
	`ask_kept` integer,
	CONSTRAINT `fk_workbook_workspace_id_workspace_id_fk` FOREIGN KEY (`workspace_id`) REFERENCES `workspace`(`id`) ON DELETE CASCADE,
	CONSTRAINT `fk_workbook_folder_id_folder_id_fk` FOREIGN KEY (`folder_id`) REFERENCES `folder`(`id`) ON DELETE SET NULL,
	CONSTRAINT `fk_workbook_owner_id_user_id_fk` FOREIGN KEY (`owner_id`) REFERENCES `user`(`id`) ON DELETE SET NULL
);
--> statement-breakpoint
CREATE TABLE `workspace` (
	`id` text PRIMARY KEY,
	`name` text NOT NULL,
	`created_at` integer NOT NULL
);
--> statement-breakpoint
CREATE INDEX `folder_workspace_idx` ON `folder` (`workspace_id`);--> statement-breakpoint
CREATE INDEX `invite_workspace_idx` ON `invite` (`workspace_id`);--> statement-breakpoint
CREATE INDEX `member_user_idx` ON `member` (`user_id`);--> statement-breakpoint
CREATE INDEX `stamp_workbook_idx` ON `stamp` (`workbook_id`);--> statement-breakpoint
CREATE INDEX `version_workbook_idx` ON `version` (`workbook_id`,`created_at`);--> statement-breakpoint
CREATE UNIQUE INDEX `version_hour_idx` ON `version` (`workbook_id`,`hour`);--> statement-breakpoint
CREATE INDEX `workbook_list_idx` ON `workbook` (`workspace_id`,`trashed_at`,`updated_at`);--> statement-breakpoint
CREATE INDEX `workbook_folder_idx` ON `workbook` (`folder_id`);