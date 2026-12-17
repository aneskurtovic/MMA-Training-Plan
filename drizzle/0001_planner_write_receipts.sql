CREATE TABLE "planner_write" (
	"user_id" text NOT NULL,
	"write_id" text NOT NULL,
	"revision" integer NOT NULL,
	CONSTRAINT "planner_write_user_id_write_id_pk" PRIMARY KEY("user_id","write_id")
);
--> statement-breakpoint
ALTER TABLE "planner_write" ADD CONSTRAINT "planner_write_user_id_user_id_fk" FOREIGN KEY ("user_id") REFERENCES "public"."user"("id") ON DELETE cascade ON UPDATE no action;