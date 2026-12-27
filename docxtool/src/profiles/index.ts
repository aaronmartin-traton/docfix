import { DocxError } from '../errors.ts';
import ae from './ae.ts';
import generic from './generic.ts';
import type { Profile } from './types.ts';

export type { Profile, Requirement } from './types.ts';

const profiles = new Map<string, Profile>([
  ['generic', generic],
  ['ae', ae],
]);

export function getProfile(name: string): Profile {
  const profile = profiles.get(name);

  if (!profile) throw new DocxError('USAGE', `Unknown profile: ${name}`);

  return profile;
}
