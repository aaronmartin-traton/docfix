import type { DocModel } from '../model/types.ts';
import type { Profile } from '../profiles/types.ts';
import type { GuardFinding } from '../diff/types.ts';
import { canonicalXml } from '../xml/canonical.ts';

function identityFindings(a: DocModel, b: DocModel, profile: Profile): GuardFinding[] {
  const identityA = profile.identity(a);
  const identityB = profile.identity(b);
  const keys = [...identityA.keys()].sort((left, right) => left.localeCompare(right));
  const result: GuardFinding[] = [];

  for (const key of keys) {
    const oldValue = identityA.get(key);
    const newValue = identityB.get(key);

    if (oldValue === undefined || oldValue === newValue) continue;

    result.push({
      code: 'IDENTITY_MISMATCH',
      severity: 'error',
      message: newValue === undefined
        ? `Document identity ${key} is missing from B: A=${oldValue}.`
        : `Document identity ${key} differs: A=${oldValue}; B=${newValue}.`,
    });
  }

  return result;
}

function propertyValue(properties: ReadonlyMap<string, string>, name: string): string | undefined {
  const normalized = name.toLowerCase();

  for (const [key, value] of properties) {
    if (key.toLowerCase() === normalized) return value;
  }

  return undefined;
}

function propertyName(instruction: string): string | undefined {
  const match = /^\s*DOCPROPERTY\s+(?:"([^"]+)"|'([^']+)'|([^\s\\]+))/i.exec(instruction);

  return match?.[1] ?? match?.[2] ?? match?.[3];
}

function fieldFindings(model: DocModel): GuardFinding[] {
  const result: GuardFinding[] = [];

  for (const field of model.fields) {
    const name = propertyName(field.instr);

    if (name === undefined) continue;

    const expected = propertyValue(model.metadata.custom, name);

    if (expected?.trim() === field.result.trim()) continue;

    result.push({
      code: 'FIELD_STALE',
      severity: 'warning',
      message: `DOCPROPERTY ${name} at ${field.loc} has result ${JSON.stringify(field.result)}; custom property is ${expected === undefined ? '(missing)' : JSON.stringify(expected)}.`,
    });
  }

  return result;
}

function changedPropertyFindings(a: DocModel, b: DocModel, prefix: string, code: 'METADATA_CHANGED' | 'LABEL_CHANGED'): GuardFinding[] {
  const keys = [...new Set([...a.metadata.custom.keys(), ...b.metadata.custom.keys()])]
    .filter((key) => key.toLowerCase().startsWith(prefix.toLowerCase()))
    .sort((left, right) => left.localeCompare(right));

  const result: GuardFinding[] = [];

  for (const key of keys) {
    const oldValue = propertyValue(a.metadata.custom, key);
    const newValue = propertyValue(b.metadata.custom, key);

    if (oldValue === newValue) continue;

    result.push({
      code,
      severity: 'warning',
      message: `Custom property ${key} changed: A=${oldValue === undefined ? '(missing)' : JSON.stringify(oldValue)}; B=${newValue === undefined ? '(missing)' : JSON.stringify(newValue)}.`,
    });
  }

  return result;
}

function customXmlContents(model: DocModel): Map<string, number> {
  const counts = new Map<string, number>();

  for (const part of model.metadata.customXmlParts) {
    const key = canonicalXml(model.pkg.bytes(part)) ?? `sha256:${model.pkg.sha256(part)}`;

    counts.set(key, (counts.get(key) ?? 0) + 1);
  }

  return counts;
}

/** Word renumbers customXml/itemN.xml on save, so identical item content under other names is no change. */
function sameCustomXmlContents(a: DocModel, b: DocModel): boolean {
  const oldCounts = customXmlContents(a);
  const newCounts = customXmlContents(b);

  if (oldCounts.size !== newCounts.size) return false;

  for (const [key, count] of oldCounts) if (newCounts.get(key) !== count) return false;

  return true;
}

function customXmlFindings(a: DocModel, b: DocModel): GuardFinding[] {
  if (sameCustomXmlContents(a, b)) return [];

  const oldParts = new Map(a.metadata.customXmlParts.map((part) => [part.toLowerCase(), part]));
  const newParts = new Map(b.metadata.customXmlParts.map((part) => [part.toLowerCase(), part]));
  const names = [...new Set([...oldParts.keys(), ...newParts.keys()])].sort((left, right) => left.localeCompare(right));
  const result: GuardFinding[] = [];

  for (const name of names) {
    const oldPart = oldParts.get(name);
    const newPart = newParts.get(name);
    let message: string | undefined;

    if (oldPart === undefined && newPart !== undefined) message = `Custom XML item ${newPart} was added.`;
    else if (newPart === undefined && oldPart !== undefined) message = `Custom XML item ${oldPart} was removed.`;
    else if (oldPart !== undefined && newPart !== undefined && a.pkg.sha256(oldPart) !== b.pkg.sha256(newPart)) {
      message = `Custom XML item ${oldPart} content changed.`;
    }

    if (message !== undefined) result.push({ code: 'CUSTOMXML_CHANGED', severity: 'warning', message });
  }

  return result;
}

export function runGuard(a: DocModel, b: DocModel, profile: Profile): GuardFinding[] {
  return [
    ...identityFindings(a, b, profile),
    ...fieldFindings(b),
    ...changedPropertyFindings(a, b, 'MX_', 'METADATA_CHANGED'),
    ...changedPropertyFindings(a, b, 'MSIP_Label_', 'LABEL_CHANGED'),
    ...customXmlFindings(a, b),
  ];
}
