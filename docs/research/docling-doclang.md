# Docling, DocLang and AI document editing

Checked 2026-12-26. Starting point: a
[video on Granite Docling V2](https://www.youtube.com/watch?v=8YHbaulLXAM) and the
[Docling](https://github.com/docling-project/docling) project.

## Conclusion

Reading documents for AI is crowded and well funded. Editing them safely is not.
So this project edits existing files in place and leaves parsing to others.

## What each project is

| | Docling | DocLang | Neodoc |
|---|---|---|---|
| Type | Python converter | XML format, v0.12 | HTML format, editor, CLI |
| Scans and complex PDFs | Yes | n/a | No |
| Page position per element | Yes | Yes | No |
| Comments | Imported from DOCX | No | Yes |
| Tracked changes | Flattened | No | Yes |
| Writes DOCX | No | n/a | Yes |
| Dependencies | Large, includes PyTorch | n/a | None |

- [DocLang](https://github.com/doclang-project/doclang) is an XML vocabulary for AI
  use, backed by IBM, NVIDIA, Red Hat, ABBYY and HumanSignal. It is still 0.x.
- Docling's [outputs](https://github.com/docling-project/docling/blob/main/docs/usage/supported_formats.md)
  do not include DOCX, so it cannot return an edited Word file.
- Docling's element references are positions such as `#/texts/1`, so they can change
  when the document does.

**For Word requirements, neither helps with editing.** Docling could be useful later
for reading scanned or PDF-only sources.

## Granite Docling V2 scores

IBM's headline 95.8 uses
[answer keys IBM revised](https://arxiv.org/abs/2611.37727), and is not comparable with
other published scores.

| Benchmark | Run by | Granite 2B | MinerU2.5-Pro |
|---|---|---:|---:|
| IBM's revised set | IBM | 95.8 | 93.0 |
| [ParseBench v2](https://github.com/run-llama/ParseBench/blob/main/leaderboard-v2.csv) | LlamaIndex | 65.9 | 77.3 |
| [OmniParseBench](https://github.com/datalab-to/omni_parse_bench/blob/main/docs/leaderboard.md) | Datalab | 70.8 | 81.7 |

- LlamaIndex and Datalab sell competing parsers.
- Most of the ParseBench gap is charts, where Granite scores 0.8.
- Datalab lists only "Granite-Docling, 2.7B". We assume that is V2.

## Evidence on AI editing

- Leading models corrupted about 25% of document content over long editing sessions,
  and basic tool use did not help
  ([DELEGATE-52](https://arxiv.org/abs/2604.15597)).
- Splitting a document into units with ids, and tracking dependencies between them,
  raised edit consistency from 56% to 76%
  ([LEDGER](https://arxiv.org/abs/2606.28379)).
- The best system scored 87.1% on Word object properties, and every system did worse
  on combined edits ([WordEval](https://arxiv.org/html/2611.10475v1)).
- Recent tests show small, model-dependent differences between HTML and Markdown
  tables ([TabVerse](https://arxiv.org/html/2606.09578)).

What this led to in [`neodoc word`](../WORD-EDITING.md): small edits addressed by id, a
required copy of the current text, refusal instead of guessing, and an automatic check
after every edit.

## Gaps nobody has filled well

- Corrections are lost when a file is converted again. In
  [Docling Studio](https://github.com/scub-france/docling-Studio/blob/main/docs/analysis-editor.md),
  a new conversion starts a new edit history.
- We found no benchmark that isolates how elements are addressed during editing.
- We found no independent test of DocLang as AI input.
