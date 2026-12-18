# DSAIL Model Card Project: Automated Codebook Coding

This pipeline applies the project codebook to a corpus of AI model cards with an open-weights LLM
(Qwen2.5-32B-Instruct) on IU Quartz GPU nodes. It exports the results as an Excel workbook.

## Task given to the model
> Read through each model card provided. Boilerplate and templates have been removed. As you read through
> each model card, reference the codebook attached. For each instance, tick the corresponding code, and give
> the relevant supporting text. You may tick each code more than once; one instance of supporting text may
> have more than one applicable code. Do not skip sections of the model cards.

To make sure no section is skipped, the script splits every card into sections and sends each section to the
model separately. A section whose answer is cut off (too many codings for one reply) is halved and coded again.
The `Section_Coverage` sheet lists every section and how many codes it received.

## Current corpus and codebook (December 2026)
- `data/raw/Combined_Model_and_System_Cards.txt`: 20 model and system cards (Anthropic, Google, OpenAI), 1,450 pages.
- `data/model_cards/`: the same 20 cards, one file each, produced by
  `python tools/split_combined_cards.py data/raw/Combined_Model_and_System_Cards.txt data/model_cards`.
  Cards with PDF page markers are grouped into sections of consecutive pages (about 4,500 characters), labelled
  `Pages a-b`, so every coding can be traced to a page. The four OpenAI cards have no page markers and are grouped
  by paragraph (`Part n`). Only the extraction notes (source file name, table rendering) are left out; every line of
  card text is in a section. The result is 907 sections.
- `data/codebook/Codes_-_Prompt.xlsm`: the 51-code codebook used for this run (the job's default).

## Inputs
- `data/codebook/`: one codebook file (`.docx`, `.pdf`, `.xlsx`, `.csv`, `.md` or `.txt`). A table with a
  `Code` column lets the script check every code label against the codebook.
- `data/model_cards/`: the model cards (`.md`, `.txt`, `.docx`, `.pdf` or `.html`), one file per card.
  Markdown headings (`#`) or Word heading styles mark the sections.

## Running on Quartz
```bash
ssh <username>@quartz.uits.iu.edu
git clone git@github.com:Mtschohl/DSAIL_MODEL_CARD_PROJECT.git
cd DSAIL_MODEL_CARD_PROJECT
bash quartz/setup_env.sh          # one time: environment + model download (~65 GB to /N/slate)
```
Edit `--account` in `quartz/run_coding.slurm`, then:
```bash
sbatch quartz/run_coding.slurm
squeue -u $USER                    # check progress; log is output/slurm-<jobid>.out
```
Run a short trial first (two short Gemini cards, 10 sections) and read the workbook before the full run:
```bash
RUN_NAME=trial sbatch quartz/run_coding.slurm --cards-only Gemini_2_0 Gemini_3_Pro
```
The full run is `sbatch quartz/run_coding.slurm` and writes `output/model_card_coding_full.xlsx`.
Every model response is saved to `output/<RUN_NAME>.cache.jsonl`. If a job stops at its time limit, submit the same
command again: answered sections come from the cache and only the rest are sent to the model.
If vLLM reports that prefix caching is not supported on the GPU, add `--no-prefix-caching`.

## Output workbook (`output/model_card_coding_<date>.xlsx`)
| Sheet | Contents |
|---|---|
| Codings | One row per code application: card, section, code, verbatim supporting text, rationale, review flags |
| Instance_Ticks | One row per supporting-text instance, with a 1 under every code ticked for it |
| Removed_Level_Ticks | Extra level ticks removed so each passage has one level per level group (see below) |
| Level_Groups | The level groups read from the codebook |
| Code_Frequency | Card × code counts of how many times each code was ticked |
| Code_Presence_0_1 | Card × code, 1 if the code appears at least once |
| Section_Coverage | Every section of every card, number of codes applied, status |
| Codebook | The codebook as parsed |
| Run_Info | Model, date, counts, and the task instructions |

**Level codes are ticked once per passage.** Codes that are numbered levels of one disclosure feature form a group:
Warning Specificity (PL-A-2.1/2.2/2.3), Warning Audience (PL-A-3.1/3.2/3.3), Tool or Agent Framing (PL-C-5.1/5.2),
Independent or Dependent System (PL-C-6.1/6.2), Impact Categorization (R-A-19.1/19.2) and Assessor Independence
(R-B-23.1/23.2/23.3). The model is told to tick only the best-fitting level for each supporting text. If it still
ticks two levels of a group for the same text, the first one it gave is kept, the kept row is flagged for review, and
the removed tick goes to `Removed_Level_Ticks`. R-A-19.3 is an add-on to R-A-19.2 (its "only tick if" rule), so it
may appear alongside R-A-19.2.

`rule_check` applies the codebook's "only tick if" rules (PL-B-4.2 needs PL-B-4.1, R-A-19.3 needs R-A-19.2,
R-B-22.2 needs R-B-22.1) to the same supporting text and flags violations.
`quote_check` reports whether the supporting text appears verbatim in the section (`exact`, `near`,
`not_found`). Rows with `needs_review = TRUE` have a quote that was not found or a code label outside the codebook, or break an "only tick if" rule.
LLM coding should be validated against a human-coded subsample (for example, Cohen's kappa) before reporting.
