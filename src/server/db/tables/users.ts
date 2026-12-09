/** Users: the people who write, review and merge. */
import type { Connection } from '../connection';

export interface UserRow {
  id: string;
  name: string;
  title: string;
  team: string;
  initials: string;
  color: string;
}

export class Users {
  constructor(private readonly sql: Connection) {}

  get(id: string): UserRow | undefined {
    return this.sql.get<UserRow>('SELECT * FROM users WHERE id = ?', id);
  }

  /** In the order they were added. */
  all(): UserRow[] {
    return this.sql.all<UserRow>('SELECT * FROM users ORDER BY rowid');
  }

  first(): UserRow | undefined {
    return this.sql.get<UserRow>('SELECT * FROM users ORDER BY rowid LIMIT 1');
  }

  insert(user: UserRow): void {
    this.sql.run(
      'INSERT INTO users (id, name, title, team, initials, color) VALUES (?,?,?,?,?,?)',
      user.id,
      user.name,
      user.title,
      user.team,
      user.initials,
      user.color,
    );
  }
}
