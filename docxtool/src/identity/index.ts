import { execFile } from 'node:child_process';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';

export type AuthorSource = 'flag' | 'config' | 'office' | 'env';

export interface AuthorIdentity {
  readonly author: string;
  readonly initials: string;
  readonly source: AuthorSource;
}

const OFFICE_KEY = 'HKCU\\Software\\Microsoft\\Office\\Common\\UserInfo';

function initialsFor(author: string): string {
  const words = author.match(/[\p{L}\p{N}]+/gu) ?? [];
  let result = '';

  for (let index = 0; index < words.length && index < 3; index += 1) {
    const word = words[index];

    if (word !== undefined) result += Array.from(word)[0]?.toLocaleUpperCase() ?? '';
  }

  return result;
}


async function configIdentity(): Promise<AuthorIdentity | undefined> {
  const override = process.env.DOCXTOOL_CONFIG;
  const appData = process.env.APPDATA;
  const path = override ?? (appData === undefined ? undefined : join(appData, 'docxtool', 'config.json'));

  if (path === undefined) return undefined;

  try {
    const text = await readFile(path, 'utf8');
    const parsed = JSON.parse(text);

    if (Object.prototype.toString.call(parsed) !== '[object Object]') return undefined;
    const author = parsed.author;
    const initials = parsed.initials;

    if (Object.prototype.toString.call(author) !== '[object String]') return undefined;

    if (Object.prototype.toString.call(initials) !== '[object String]' || author.trim().length === 0) return undefined;

    return { author, initials, source: 'config' };
  } catch {
    return undefined;
  }
}

function registryValue(name: 'UserName' | 'UserInitials'): Promise<string | undefined> {
  return new Promise((resolve) => {
    execFile('reg', ['query', OFFICE_KEY, '/v', name], { encoding: 'utf8', windowsHide: true }, (error, stdout) => {
      if (error !== null) {
        resolve(undefined);

        return;
      }

      const match = new RegExp(`^\\s*${name}\\s+REG_\\w+\\s+(.+?)\\s*$`, 'imu').exec(stdout);
      const value = match?.[1]?.trim();
      resolve(value === undefined || value.length === 0 ? undefined : value);
    });
  });
}

async function officeIdentity(): Promise<AuthorIdentity | undefined> {
  const [author, initials] = await Promise.all([registryValue('UserName'), registryValue('UserInitials')]);

  if (author === undefined) return undefined;

  return { author, initials: initials ?? initialsFor(author), source: 'office' };
}

export async function resolveAuthor(flag: string | undefined): Promise<AuthorIdentity> {
  if (flag !== undefined) return { author: flag, initials: initialsFor(flag), source: 'flag' };

  const config = await configIdentity();

  if (config !== undefined) return config;
  const office = await officeIdentity();

  if (office !== undefined) return office;
  const author = process.env.USERNAME ?? '';

  return { author, initials: initialsFor(author), source: 'env' };
}

export function isoNow(): string {
  return new Date().toISOString().replace(/\.\d{3}Z$/u, 'Z');
}
