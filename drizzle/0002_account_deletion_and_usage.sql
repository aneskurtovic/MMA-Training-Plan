CREATE TABLE "deleted_account" (
	"status_key" text PRIMARY KEY NOT NULL
);
--> statement-breakpoint
CREATE TABLE "usage_count" (
	"day" date NOT NULL,
	"action" text NOT NULL,
	"count" integer NOT NULL,
	CONSTRAINT "usage_count_day_action_pk" PRIMARY KEY("day","action")
);
