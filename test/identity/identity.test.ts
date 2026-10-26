import { describe, expect, test } from 'bun:test';
import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { isoNow, resolveAuthor } from '../../src/identity/index.ts';

function restoreEnv(name: 'APPDATA' | 'DOCXTOOL_CONFIG' | 'USERNAME', value: string | undefined): void {
  if (value === undefined) {
    delete process.env[name];

    return;
  }

  process.env[name] = value;
}

describe('author identity', () => {
  test('uses flag, DOCXTOOL_CONFIG, then the APPDATA config path', async () => {
    const originalAppData = process.env.APPDATA;
    const originalConfig = process.env.DOCXTOOL_CONFIG;
    const originalUsername = process.env.USERNAME;
    const directory = await mkdtemp(join(tmpdir(), 'docxtool-identity-'));
    const appData = join(directory, 'appdata');
    const appConfig = join(appData, 'docxtool', 'config.json');
    const overrideConfig = join(directory, 'override.json');

    try {
      await mkdir(join(appData, 'docxtool'), { recursive: true });
      await writeFile(appConfig, JSON.stringify({ author: 'APPDATA Author', initials: 'AA' }));
      await writeFile(overrideConfig, JSON.stringify({ author: 'Override Author', initials: 'OA' }));
      process.env.APPDATA = appData;
      process.env.DOCXTOOL_CONFIG = overrideConfig;
      process.env.USERNAME = 'Environment User';

      expect(await resolveAuthor('Flag Author')).toEqual({ author: 'Flag Author', initials: 'FA', source: 'flag' });
      expect(await resolveAuthor(undefined)).toEqual({ author: 'Override Author', initials: 'OA', source: 'config' });

      delete process.env.DOCXTOOL_CONFIG;
      expect(await resolveAuthor(undefined)).toEqual({ author: 'APPDATA Author', initials: 'AA', source: 'config' });
    } finally {
      restoreEnv('APPDATA', originalAppData);
      restoreEnv('DOCXTOOL_CONFIG', originalConfig);
      restoreEnv('USERNAME', originalUsername);
      await rm(directory, { recursive: true, force: true });
    }
  });

  test('returns an ISO timestamp without milliseconds', () => {
    expect(isoNow()).toMatch(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z$/u);
  });
});
