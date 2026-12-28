import {
  index,
  integer,
  primaryKey,
  sqliteTable,
  text,
  uniqueIndex
} from 'drizzle-orm/sqlite-core';

// Better Auth tables. After adding an auth plugin, run
// `pnpm run auth:generate --yes`, copy only its new tables and columns from the
// generated `auth-schema.ts` into this section, then delete that file.

export const user = sqliteTable('user', {
  id: text('id').primaryKey(),
  name: text('name').notNull(),
  email: text('email').notNull().unique(),
  emailVerified: integer('email_verified', { mode: 'boolean' })
    .notNull()
    .default(false),
  image: text('image'),
  createdAt: integer('created_at', { mode: 'timestamp' })
    .notNull()
    .$defaultFn(() => new Date()),
  updatedAt: integer('updated_at', { mode: 'timestamp' })
    .notNull()
    .$defaultFn(() => new Date()),
  role: text('role'),
  banned: integer('banned', { mode: 'boolean' }).default(false),
  banReason: text('ban_reason'),
  banExpires: integer('ban_expires', { mode: 'timestamp' })
});

export const session = sqliteTable('session', {
  id: text('id').primaryKey(),
  expiresAt: integer('expires_at', { mode: 'timestamp' }).notNull(),
  token: text('token').notNull().unique(),
  createdAt: integer('created_at', { mode: 'timestamp' }).notNull(),
  updatedAt: integer('updated_at', { mode: 'timestamp' }).notNull(),
  ipAddress: text('ip_address'),
  userAgent: text('user_agent'),
  userId: text('user_id')
    .notNull()
    .references(() => user.id, { onDelete: 'cascade' }),
  impersonatedBy: text('impersonated_by')
});

export const account = sqliteTable('account', {
  id: text('id').primaryKey(),
  accountId: text('account_id').notNull(),
  providerId: text('provider_id').notNull(),
  userId: text('user_id')
    .notNull()
    .references(() => user.id, { onDelete: 'cascade' }),
  accessToken: text('access_token'),
  refreshToken: text('refresh_token'),
  idToken: text('id_token'),
  accessTokenExpiresAt: integer('access_token_expires_at', {
    mode: 'timestamp'
  }),
  refreshTokenExpiresAt: integer('refresh_token_expires_at', {
    mode: 'timestamp'
  }),
  scope: text('scope'),
  password: text('password'),
  createdAt: integer('created_at', { mode: 'timestamp' }).notNull(),
  updatedAt: integer('updated_at', { mode: 'timestamp' }).notNull()
});

export const verification = sqliteTable('verification', {
  id: text('id').primaryKey(),
  identifier: text('identifier').notNull(),
  value: text('value').notNull(),
  expiresAt: integer('expires_at', { mode: 'timestamp' }).notNull(),
  createdAt: integer('created_at', { mode: 'timestamp' }).$defaultFn(
    () => new Date()
  ),
  updatedAt: integer('updated_at', { mode: 'timestamp' }).$defaultFn(
    () => new Date()
  )
});

// Quadrille's own tables. A workbook's contents and the file it came from are
// private Storage objects; the rows here only hold their keys.

const id = () => text('id').primaryKey();
const time = (name: string) => integer(name, { mode: 'timestamp_ms' });

export type Role = 'owner' | 'editor' | 'viewer';

export const workspace = sqliteTable('workspace', {
  id: id(),
  name: text('name').notNull(),
  createdAt: time('created_at').notNull()
});

const workspaceId = () =>
  text('workspace_id')
    .notNull()
    .references(() => workspace.id, { onDelete: 'cascade' });

export const member = sqliteTable(
  'member',
  {
    workspaceId: workspaceId(),
    userId: text('user_id')
      .notNull()
      .references(() => user.id, { onDelete: 'cascade' }),
    role: text('role').$type<Role>().notNull(),
    /** May stamp ranges; a viewer never can */
    canApprove: integer('can_approve', { mode: 'boolean' }).notNull(),
    createdAt: time('created_at').notNull()
  },
  (t) => [
    primaryKey({ columns: [t.workspaceId, t.userId] }),
    index('member_user_idx').on(t.userId)
  ]
);

export const invite = sqliteTable(
  'invite',
  {
    id: id(),
    workspaceId: workspaceId(),
    email: text('email').notNull(),
    role: text('role').$type<Role>().notNull(),
    canApprove: integer('can_approve', { mode: 'boolean' }).notNull(),
    /** SHA-256 of the token in the link, so the database can't open it */
    tokenHash: text('token_hash').notNull().unique(),
    invitedBy: text('invited_by').notNull(),
    createdAt: time('created_at').notNull(),
    expiresAt: time('expires_at').notNull(),
    acceptedAt: time('accepted_at')
  },
  (t) => [index('invite_workspace_idx').on(t.workspaceId)]
);

export const folder = sqliteTable(
  'folder',
  {
    id: id(),
    workspaceId: workspaceId(),
    name: text('name').notNull(),
    createdAt: time('created_at').notNull()
  },
  (t) => [index('folder_workspace_idx').on(t.workspaceId)]
);

export const workbook = sqliteTable(
  'workbook',
  {
    id: id(),
    workspaceId: workspaceId(),
    folderId: text('folder_id').references(() => folder.id, {
      onDelete: 'set null'
    }),
    name: text('name').notNull(),
    ownerId: text('owner_id').references(() => user.id, {
      onDelete: 'set null'
    }),
    /** Storage key of the newest contents */
    key: text('key').notNull(),
    /** Storage key of the .xlsx file it came from */
    originalKey: text('original_key'),
    size: integer('size').notNull(),
    /** Goes up by 1 with every save */
    revision: integer('revision').notNull(),
    createdAt: time('created_at').notNull(),
    updatedAt: time('updated_at').notNull(),
    updatedBy: text('updated_by').notNull(),
    trashedAt: time('trashed_at'),
    // The pen: who may save right now
    penUserId: text('pen_user_id'),
    penName: text('pen_name'),
    penToken: text('pen_token'),
    penUntil: time('pen_until'),
    askUserId: text('ask_user_id'),
    askName: text('ask_name'),
    askAt: time('ask_at'),
    askKept: integer('ask_kept', { mode: 'boolean' })
  },
  (t) => [
    index('workbook_list_idx').on(t.workspaceId, t.trashedAt, t.updatedAt),
    index('workbook_folder_idx').on(t.folderId)
  ]
);

const workbookId = () =>
  text('workbook_id')
    .notNull()
    .references(() => workbook.id, { onDelete: 'cascade' });

export const version = sqliteTable(
  'version',
  {
    id: id(),
    workbookId: workbookId(),
    key: text('key').notNull(),
    size: integer('size').notNull(),
    revision: integer('revision').notNull(),
    /** Hours since 1970; null for a named version */
    hour: integer('hour'),
    name: text('name'),
    savedBy: text('saved_by').notNull(),
    createdAt: time('created_at').notNull()
  },
  (t) => [
    index('version_workbook_idx').on(t.workbookId, t.createdAt),
    uniqueIndex('version_hour_idx').on(t.workbookId, t.hour)
  ]
);

export const stamp = sqliteTable(
  'stamp',
  {
    id: id(),
    workbookId: workbookId(),
    sheetId: text('sheet_id').notNull(),
    range: text('range', { mode: 'json' })
      .$type<{
        startRow: number;
        endRow: number;
        startColumn: number;
        endColumn: number;
      }>()
      .notNull(),
    approverId: text('approver_id').references(() => user.id, {
      onDelete: 'set null'
    }),
    approverName: text('approver_name').notNull(),
    requestedBy: text('requested_by').notNull(),
    requestedAt: time('requested_at').notNull(),
    stampedBy: text('stamped_by'),
    stampedAt: time('stamped_at'),
    fingerprint: text('fingerprint')
  },
  (t) => [index('stamp_workbook_idx').on(t.workbookId)]
);

export const link = sqliteTable('link', {
  /** 128 random bits; having it is the permission to look */
  token: text('token').primaryKey(),
  workbookId: workbookId().unique(),
  canDownload: integer('can_download', { mode: 'boolean' }).notNull(),
  createdBy: text('created_by').notNull(),
  createdAt: time('created_at').notNull()
});

export const star = sqliteTable(
  'star',
  {
    userId: text('user_id')
      .notNull()
      .references(() => user.id, { onDelete: 'cascade' }),
    workbookId: workbookId()
  },
  (t) => [primaryKey({ columns: [t.userId, t.workbookId] })]
);

/** Uploads that were allowed and aren't finished. */
export const upload = sqliteTable('upload', {
  id: id(),
  userId: text('user_id')
    .notNull()
    .references(() => user.id, { onDelete: 'cascade' }),
  workspaceId: workspaceId(),
  /** Null for a workbook that doesn't exist yet */
  workbookId: text('workbook_id'),
  key: text('key').notNull(),
  size: integer('size').notNull(),
  createdAt: time('created_at').notNull()
});

/** Emails a workspace sent on a day, such as 2026-05-14. */
export const emailCount = sqliteTable(
  'email_count',
  {
    workspaceId: workspaceId(),
    day: text('day').notNull(),
    count: integer('count').notNull()
  },
  (t) => [primaryKey({ columns: [t.workspaceId, t.day] })]
);
