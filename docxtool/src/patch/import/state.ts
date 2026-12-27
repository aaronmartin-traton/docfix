import type { DocModel } from '../../model/types.ts';
import type { XmlElement } from '../../xml/index.ts';
import { isWord, visitElements, wordAttribute } from './xml.ts';

export interface ImportState {
  readonly createdParts: Set<string>;
  readonly copiedParts: Map<string, string>;
  readonly copiedRelationships: Map<string, string>;
  readonly mediaByHash: Map<string, string>;
  readonly bookmarkNames: Set<string>;
  readonly styleIds: Set<string>;
  readonly styleDefinitions: Map<string, XmlElement>;
  readonly numberedIds: Map<string, string>;
  readonly targetAbstracts: Map<string, { readonly id: string }>;
  readonly targetNums: Map<string, string>;
  targetStylesPart: string | undefined;
  targetNumberingPart: string | undefined;
  targetStylesIsNew: boolean;
  targetNumberingIsNew: boolean;
  targetStylesLoaded: boolean;
  targetNumberingLoaded: boolean;
  readonly sourceStylesParts: Map<DocModel, string | undefined>;
  readonly sourceNumberingParts: Map<DocModel, string | undefined>;
  readonly styleLoaded: Set<DocModel>;
}

export function createImportState(target: DocModel): ImportState {
  const bookmarkNames = new Set<string>();

  for (const part of target.pkg.partNames) {
    if (!part.toLowerCase().endsWith('.xml')) continue;

    const document = target.pkg.xml(part);
    visitElements(document.root, (element) => {
      if (isWord(element) && element.local === 'bookmarkStart') {
        const name = wordAttribute(element, 'name');

        if (name !== undefined) bookmarkNames.add(name);
      }
    });
  }

  return {
    createdParts: new Set<string>(),
    copiedParts: new Map<string, string>(),
    copiedRelationships: new Map<string, string>(),
    mediaByHash: new Map<string, string>(),
    bookmarkNames,
    styleIds: new Set<string>(),
    styleDefinitions: new Map<string, XmlElement>(),
    numberedIds: new Map<string, string>(),
    targetAbstracts: new Map<string, { readonly id: string }>(),
    targetNums: new Map<string, string>(),
    targetStylesPart: undefined,
    targetNumberingPart: undefined,
    targetStylesIsNew: false,
    targetNumberingIsNew: false,
    targetStylesLoaded: false,
    targetNumberingLoaded: false,
    sourceStylesParts: new Map<DocModel, string | undefined>(),
    sourceNumberingParts: new Map<DocModel, string | undefined>(),
    styleLoaded: new Set<DocModel>(),
  };
}
