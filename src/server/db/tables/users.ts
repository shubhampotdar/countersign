/**
 * People: who writes, reviews and merges, and, for those who can sign in,
 * their account. Reads return the profile only (what other people see);
 * the email, role and password hash are read on purpose, by the methods that
 * name them, so a page listing people cannot send them by accident.
 */
import type { InstanceRole } from '../../../shared/api/identity';
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface UserRow {
  id: string;
  name: string;
  title: string;
  team: string;
  initials: string;
  color: string;
}

/** A person with their account: what they see of themselves. */
export interface AccountRow extends UserRow {
  /** null for a person who cannot sign in (the sample people) */
  email: string | null;
  role: InstanceRole;
  createdAt: string;
}

const PROFILE = 'id, name, title, team, initials, color';
const ACCOUNT = `${PROFILE}, email, role, created_at`;

export class Users {
  constructor(private readonly sql: Connection) {}

  get(id: string): UserRow | undefined {
    return this.sql.get<UserRow>(`SELECT ${PROFILE} FROM users WHERE id = ?`, id);
  }

  /** In the order they were added. */
  all(): UserRow[] {
    return this.sql.all<UserRow>(`SELECT ${PROFILE} FROM users ORDER BY rowid`);
  }

  /** `userId` and everyone who shares a workspace with them, in the order they were added. */
  colleaguesOf(userId: string): UserRow[] {
    return this.sql.all<UserRow>(
      `SELECT ${PROFILE} FROM users WHERE id = ? OR id IN (
         SELECT theirs.user_id FROM workspace_members mine
         JOIN workspace_members theirs ON theirs.workspace_id = mine.workspace_id
         WHERE mine.user_id = ?)
       ORDER BY rowid`,
      userId,
      userId,
    );
  }

  /** The first sample person: who the demo's visitor is until they choose. */
  firstSample(): UserRow | undefined {
    return this.sql.get<UserRow>(
      `SELECT ${PROFILE} FROM users WHERE sample = 1 AND password_hash IS NULL ORDER BY rowid LIMIT 1`,
    );
  }

  /**
   * Sample person `id`, whom demo mode lets a visitor become: one the demo's
   * seed made, never inferred from a missing password.
   */
  sample(id: string): UserRow | undefined {
    return this.sql.get<UserRow>(
      `SELECT ${PROFILE} FROM users WHERE id = ? AND sample = 1 AND password_hash IS NULL`,
      id,
    );
  }

  account(id: string): AccountRow | undefined {
    return this.sql.get<AccountRow>(`SELECT ${ACCOUNT} FROM users WHERE id = ?`, id);
  }

  /** `email` lower-cased, as every address is stored. */
  /** Someone's email address; null for a person without an account. */
  emailOf(id: string): string | null {
    return (
      this.sql.get<{ email: string | null }>('SELECT email FROM users WHERE id = ?', id)?.email ??
      null
    );
  }

  byEmail(email: string): AccountRow | undefined {
    return this.sql.get<AccountRow>(`SELECT ${ACCOUNT} FROM users WHERE email = ?`, email);
  }

  /** null when the person has no password (they cannot sign in with one). */
  passwordHash(id: string): string | null {
    const row = this.sql.get<{ passwordHash: string | null }>(
      'SELECT password_hash FROM users WHERE id = ?',
      id,
    );
    return row?.passwordHash ?? null;
  }

  /** People who can sign in with a password. */
  countAccounts(): number {
    return this.sql.scalar('SELECT COUNT(*) AS n FROM users WHERE password_hash IS NOT NULL');
  }

  /** Administrators, with or without a password yet. None means a fresh install. */
  countAdmins(): number {
    return this.sql.scalar("SELECT COUNT(*) AS n FROM users WHERE role = 'admin'");
  }

  /** A person without an account, who cannot sign in. */
  insert(user: UserRow): void {
    this.insertPerson(user, 0);
  }

  /** One of the demo's sample people (D9); only the demo's seed makes them. */
  insertSample(user: UserRow): void {
    this.insertPerson(user, 1);
  }

  private insertPerson(user: UserRow, sample: 0 | 1): void {
    this.sql.run(
      'INSERT INTO users (id, name, title, team, initials, color, sample, created_at) VALUES (?,?,?,?,?,?,?,?)',
      user.id,
      user.name,
      user.title,
      user.team,
      user.initials,
      user.color,
      sample,
      timestamp(),
    );
  }

  /** A person who signs in with `email`; `passwordHash` null until they set one. */
  insertAccount(
    user: UserRow & { email: string; role: InstanceRole; passwordHash: string | null },
  ): void {
    this.sql.run(
      `INSERT INTO users (id, name, title, team, initials, color, email, role, password_hash, created_at)
       VALUES (?,?,?,?,?,?,?,?,?,?)`,
      user.id,
      user.name,
      user.title,
      user.team,
      user.initials,
      user.color,
      user.email,
      user.role,
      user.passwordHash,
      timestamp(),
    );
  }

  setEmail(id: string, email: string): void {
    this.sql.run('UPDATE users SET email = ? WHERE id = ?', email, id);
  }

  setPasswordHash(id: string, hash: string): void {
    this.sql.run('UPDATE users SET password_hash = ? WHERE id = ?', hash, id);
  }

  setRole(id: string, role: InstanceRole): void {
    this.sql.run('UPDATE users SET role = ? WHERE id = ?', role, id);
  }

  setProfile(id: string, profile: Pick<UserRow, 'name' | 'title' | 'team' | 'initials'>): void {
    this.sql.run(
      'UPDATE users SET name = ?, title = ?, team = ?, initials = ? WHERE id = ?',
      profile.name,
      profile.title,
      profile.team,
      profile.initials,
      id,
    );
  }
}
