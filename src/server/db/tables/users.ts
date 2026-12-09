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

  /** The first person without a password: who the demo's visitor is until they choose. */
  firstSample(): UserRow | undefined {
    return this.sql.get<UserRow>(
      `SELECT ${PROFILE} FROM users WHERE password_hash IS NULL ORDER BY rowid LIMIT 1`,
    );
  }

  account(id: string): AccountRow | undefined {
    return this.sql.get<AccountRow>(`SELECT ${ACCOUNT} FROM users WHERE id = ?`, id);
  }

  /** `email` lower-cased, as every address is stored. */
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

  /** People who can sign in with a password. None means a fresh install. */
  countAccounts(): number {
    return this.sql.scalar('SELECT COUNT(*) AS n FROM users WHERE password_hash IS NOT NULL');
  }

  /** A person without an account, such as a sample person. */
  insert(user: UserRow): void {
    this.sql.run(
      'INSERT INTO users (id, name, title, team, initials, color, created_at) VALUES (?,?,?,?,?,?,?)',
      user.id,
      user.name,
      user.title,
      user.team,
      user.initials,
      user.color,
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
