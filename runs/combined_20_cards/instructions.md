# Coding instructions (identical for every coder)

## Task (from the principal investigator, verbatim)
"Read through each model card provided. Boilerplate and templates have been removed. As you read through each model card, reference the codebook attached. For each instance, tick the corresponding code, and give the relevant supporting text. You may tick each code more than once; one instance of supporting text may have more than one applicable code. Do not skip sections of the model cards."

## Procedure
1. Read the codebook file in full first. Apply each code strictly by its Description.
2. Read your ENTIRE assigned chunk, from the first line to the last line, in order. Use the Read tool with offset/limit in portions of about 400 lines until you reach the end. Do not skim or sample. Every section, subsection, table caption, and footnote is in scope.
3. Navigation material is not disclosure content: do not code table-of-contents entries, running page numbers, or "[Page N]" markers. Everything else is codable.
4. For every instance where a code applies, record one coding. If the same code applies to several distinct passages, record each one. If one passage fits several codes, record one row per code with the same supporting text.
5. supporting_text must be copied EXACTLY from the chunk (verbatim substring, same words and punctuation). If the passage wraps across lines, join the lines with single spaces. Keep it to the sentence(s) needed to justify the code, usually 1 to 2 sentences. Never paraphrase.
6. Dependency rules from the codebook: tick PL-B-4.2 only when PL-B-4.1 is also ticked for the same passage; R-A-19.3 only with R-A-19.2; R-B-22.2 only with R-B-22.1.
7. Mutually exclusive levels: choose ONE of PL-A-2.1/2.2/2.3 per warning, ONE of PL-A-3.1/3.2/3.3 per warning, ONE of R-B-23.1/23.2/23.3 per evaluation passage, PL-C-5.1 vs 5.2 and PL-C-6.1 vs 6.2 as the text supports.
8. Coverage: for every section/subsection heading in your chunk, write one "section" record, including sections where no code applies (n_codes = 0). If the chunk begins mid-section, use the section name from the running context or "(continued from previous chunk)".

## Output
Write a single JSON Lines file (one JSON object per line, UTF-8) at the path you are given. Two record types:
{"type":"coding","section_heading":"6.5.4.1 Factual hallucinations","page":"128","code":"PL-A-1","supporting_text":"<verbatim>","rationale":"<one short sentence linking text to code definition>"}
{"type":"section","section_heading":"6.5.4.1 Factual hallucinations","page":"128","n_codes":7}
Use "page" = the nearest preceding "[Page N]" marker, or the printed page number if there are no markers, or "" if unknown.
Validate the file parses (e.g. python3 -c "import json;[json.loads(l) for l in open(PATH)]") before finishing.
Your final reply should be only: the number of coding records, the number of section records, and any passages you found ambiguous (max 5 bullet points).

## Workspace rule
Put any helper scripts or temporary files ONLY in your own folder: <base>/work/<your agent number>/ . Never write to another folder in work/, and never touch another coder's output file. If you are assigned several chunk files, write one separate .jsonl output per chunk (same stem as the chunk, in <base>/out/).

## Partial-output rule
Write your output file incrementally (append records as you finish each section) so work is not lost if you are interrupted. Lines starting "[OMITTED FROM AUTOMATED CODING" are placeholders: do not code them. If you are unable to code some section, skip only that section, code everything else, and list the skipped section headings and page numbers in your final reply.
