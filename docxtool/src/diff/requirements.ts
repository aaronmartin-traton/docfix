import type { DocModel, View } from '../model/types.ts';
import type { Profile, Requirement } from '../profiles/types.ts';
import type { GuardFinding, HunkDraft } from './types.ts';
import { wordDiff } from './words.ts';

interface RequirementDiff {
  readonly hunks: HunkDraft[];
  readonly findings: GuardFinding[];
}

function requirementText(requirement: Requirement, view: View): string {
  return requirement.text(view);
}

function sameText(profile: Profile, left: string, right: string): boolean {
  const leftText = profile.name === 'ae' ? left : left.replace(/\u00a0/g, '\u0000');
  const rightText = profile.name === 'ae' ? right : right.replace(/\u00a0/g, '\u0000');

  return profile.normalize(leftText) === profile.normalize(rightText);
}


function draft(op: HunkDraft['op'], id: string, oldRequirement: Requirement | undefined, newRequirement: Requirement | undefined, view: View, notes: readonly string[] = []): HunkDraft {
  const oldText = oldRequirement === undefined ? undefined : requirementText(oldRequirement, view);
  const newText = newRequirement === undefined ? undefined : requirementText(newRequirement, view);

  return {
    kind: 'requirement',
    op,
    story: 'body',
    oldLoc: oldRequirement?.startLoc,
    newLoc: newRequirement?.startLoc,
    oldEndLoc: oldRequirement?.endLoc,
    newEndLoc: newRequirement?.endLoc,
    key: id,
    oldText,
    newText,
    words: op === 'changed' && oldText !== undefined && newText !== undefined ? wordDiff(oldText, newText) : undefined,
    notes,
  };
}

function twNumber(token: string): number {
  return Number(token.slice(2));
}

/**
 * The TW the document is currently being edited in: the newest token that at least two requirements
 * carry. One requirement alone is no evidence, so it never counts as current.
 */
function currentTwToken(requirements: readonly Requirement[]): string | undefined {
  const counts = new Map<string, number>();

  for (const requirement of requirements) {
    if (requirement.lastModified === undefined) continue;
    const token = requirement.lastModified.toUpperCase();

    counts.set(token, (counts.get(token) ?? 0) + 1);
  }

  let newest: string | undefined;

  for (const [token, count] of counts) {
    if (count >= 2 && (newest === undefined || twNumber(token) > twNumber(newest))) newest = token;
  }

  return newest;
}

/** A changed requirement is fine when its token moved, or already names the TW the document is on. */
function tokenAdvanced(oldRequirement: Requirement, newRequirement: Requirement, currentTw: string | undefined): boolean {
  const oldToken = oldRequirement.lastModified?.toUpperCase();
  const newToken = newRequirement.lastModified?.toUpperCase();

  if (oldToken === undefined || newToken === undefined) return false;

  return oldToken !== newToken || newToken === currentTw;
}

export function diffRequirements(oldModel: DocModel, newModel: DocModel, profile: Profile, view: View): RequirementDiff {
  const oldRequirements = profile.requirements(oldModel, view);
  const newRequirements = profile.requirements(newModel, view);
  const groupKey = (requirement: Requirement): string => `${requirement.context}\u0000${requirement.id}`;
  const oldGroups = new Map<string, Requirement[]>();
  const newGroups = new Map<string, Requirement[]>();

  for (const requirement of oldRequirements) {
    const key = groupKey(requirement);
    const group = oldGroups.get(key);

    if (group) group.push(requirement);
    else oldGroups.set(key, [requirement]);
  }

  for (const requirement of newRequirements) {
    const key = groupKey(requirement);
    const group = newGroups.get(key);

    if (group) group.push(requirement);
    else newGroups.set(key, [requirement]);
  }

  const currentTw = currentTwToken(newRequirements);
  const hunks: HunkDraft[] = [];
  const findings: GuardFinding[] = [];
  const keys = new Set([...oldGroups.keys(), ...newGroups.keys()]);

  for (const key of keys) {
    const oldGroup = oldGroups.get(key) ?? [];
    const newGroup = newGroups.get(key) ?? [];
    const exemplar = oldGroup[0] ?? newGroup[0];

    if (exemplar === undefined) continue;

    if (oldGroup.length === 0) {
      for (const requirement of newGroup) hunks.push(draft('added', requirement.id, undefined, requirement, view));
      continue;
    }

    if (newGroup.length === 0) {
      for (const requirement of oldGroup) hunks.push(draft('removed', requirement.id, requirement, undefined, view));
      continue;
    }

    if (oldGroup.length !== 1 || newGroup.length !== 1) {
      const oldLocs = oldGroup.map((requirement) => requirement.startLoc).join(', ');
      const newLocs = newGroup.map((requirement) => requirement.startLoc).join(', ');

      findings.push({
        code: 'REQUIREMENT_MATCH_AMBIGUOUS',
        severity: 'warning',
        message: `Requirement ${exemplar.id} has ambiguous ${exemplar.context} matches (A: ${oldLocs}; B: ${newLocs}); no requirement pairing was reported.`,
      });
      continue;
    }

    const oldRequirement = oldGroup[0];
    const newRequirement = newGroup[0];

    if (oldRequirement === undefined || newRequirement === undefined) continue;

    const oldText = requirementText(oldRequirement, view);
    const newText = requirementText(newRequirement, view);

    if (sameText(profile, oldText, newText)) continue;
    const notes: string[] = [];

    if (!tokenAdvanced(oldRequirement, newRequirement, currentTw)) notes.push('lastModified TW token did not advance or is missing');
    hunks.push(draft('changed', oldRequirement.id, oldRequirement, newRequirement, view, notes));
  }

  return { hunks, findings };
}
