declare module '*.ps1' {
  const script: string;
  export default script;
}

declare module '*.cs' {
  const source: string;
  export default source;
}
