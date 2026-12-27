export type XmlNode = XmlElement | XmlText;

export interface XmlText {
  readonly kind: 'text';
  readonly start: number;
  readonly end: number;
  readonly value: string;
  readonly cdata: boolean;
}

export interface XmlAttr {
  readonly name: string;
  readonly ns: string;
  readonly local: string;
  readonly value: string;
  readonly start: number;
  readonly end: number;
}

export interface XmlElement {
  readonly kind: 'element';
  readonly name: string;
  readonly ns: string;
  readonly local: string;
  readonly attrs: readonly XmlAttr[];
  readonly children: readonly XmlNode[];
  readonly parent: XmlElement | undefined;
  readonly start: number;
  readonly openEnd: number;
  readonly closeStart: number;
  readonly end: number;
  attr(ns: string, local: string): string | undefined;
}

export interface XmlDocument {
  readonly source: Uint8Array;
  readonly root: XmlElement;
  text(start: number, end: number): string;
}

export interface Splice {
  readonly start: number;
  readonly end: number;
  readonly insert: string | Uint8Array;
}
