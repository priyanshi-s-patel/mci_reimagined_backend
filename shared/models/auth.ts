import { sql } from "drizzle-orm";
import { index, jsonb, pgTable, timestamp, varchar } from "drizzle-orm/pg-core";

// Session storage table.
// (IMPORTANT) This table is mandatory for Replit Auth, don't drop it.
export const sessions = pgTable(
  "sessions",
  {
    sid: varchar("sid").primaryKey(),
    sess: jsonb("sess").notNull(),
    expire: timestamp("expire").notNull(),
  },
  (table) => [index("IDX_session_expire").on(table.expire)]
);

// Approval status for new users - pending users cannot access the app
export const approvalStatusEnum = ["pending", "approved"] as const;
export type ApprovalStatus = typeof approvalStatusEnum[number];

// User storage table.
// (IMPORTANT) This table is mandatory for Replit Auth, don't drop it.
export const users = pgTable("users", {
  id: varchar("id").primaryKey().default(sql`gen_random_uuid()`),
  email: varchar("email").unique(),
  firstName: varchar("first_name"),
  lastName: varchar("last_name"),
  profileImageUrl: varchar("profile_image_url"),
  createdAt: timestamp("created_at").defaultNow(),
  updatedAt: timestamp("updated_at").defaultNow(),
  role: varchar("role").notNull().default("user"),
  isSuspended: varchar("is_suspended").notNull().default("false"),
  defaultProjectId: varchar("default_project_id"),
  // Approval status - new users are 'pending' until approved by an admin
  approvalStatus: varchar("approval_status").notNull().default("pending"),
  // For client admins: which client approved this user (enables tenant-scoped pending user lists)
  approvedByClientId: varchar("approved_by_client_id"),
  approvedAt: timestamp("approved_at"),
});

export type UpsertUser = typeof users.$inferInsert;
export type User = typeof users.$inferSelect;
