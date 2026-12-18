#!/usr/bin/env python3
"""
Qualitative coding of AI model cards against a codebook, using a locally hosted
open-weights LLM (designed for IU Quartz GPU nodes).

Task given to the model (verbatim from the project lead):
  Read through each model card provided. Boilerplate and templates have been
  removed. As you read through each model card, reference the codebook attached.
  For each instance, tick the corresponding code, and give the relevant
  supporting text. You may tick each code more than once; one instance of
  supporting text may have more than one applicable code. Do not skip sections
  of the model cards. When you finish, export the data as an excel spreadsheet.

Coverage guarantee: every model card is split into its sections, and every
section is sent to the model individually. The Section_Coverage sheet records
each section so that nothing is skipped silently.

Long or dense sections whose answer is cut off are halved and coded again, and every
response is cached (output/<name>.cache.jsonl) so a stopped job resumes on resubmission.

Usage:
  python code_model_cards.py --cards data/model_cards --codebook data/codebook/codebook.docx \
      --out output/model_card_coding.xlsx --backend vllm --model Qwen/Qwen2.5-32B-Instruct
"""
from __future__ import annotations

import argparse
import datetime as dt
import difflib
import hashlib
import json
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment

TASK_INSTRUCTIONS = (
    "Read through each model card provided. Boilerplate and templates have been removed. "
    "As you read through each model card, reference the codebook attached. For each instance, "
    "tick the corresponding code, and give the relevant supporting text. You may tick each code "
    "more than once; one instance of supporting text may have more than one applicable code. "
    "Do not skip sections of the model cards."
)

CARD_EXTS = {".md", ".markdown", ".txt", ".docx", ".pdf", ".html", ".htm"}


# --------------------------------------------------------------------------- #
# Reading files
# --------------------------------------------------------------------------- #
def read_text(path: Path) -> str:
    ext = path.suffix.lower()
    if ext == ".docx":
        import docx

        d = docx.Document(str(path))
        lines = []
        for p in d.paragraphs:
            style = (p.style.name or "").lower() if p.style is not None else ""
            m = re.match(r"heading (\d)", style)
            if m and p.text.strip():
                lines.append("#" * int(m.group(1)) + " " + p.text.strip())
            elif style == "title" and p.text.strip():
                lines.append("# " + p.text.strip())
            else:
                lines.append(p.text)
        for t in d.tables:
            for row in t.rows:
                lines.append(" | ".join(c.text.strip() for c in row.cells))
        return "\n".join(lines)
    if ext == ".pdf":
        import pdfplumber

        with pdfplumber.open(str(path)) as pdf:
            return "\n".join((pg.extract_text() or "") for pg in pdf.pages)
    if ext in {".html", ".htm"}:
        raw = path.read_text(encoding="utf-8", errors="replace")
        raw = re.sub(r"<h([1-6])[^>]*>", lambda m: "\n" + "#" * int(m.group(1)) + " ", raw, flags=re.I)
        raw = re.sub(r"<(script|style).*?</\1>", "", raw, flags=re.S | re.I)
        raw = re.sub(r"<br\s*/?>|</p>|</li>|</h[1-6]>", "\n", raw, flags=re.I)
        return re.sub(r"<[^>]+>", "", raw)
    return path.read_text(encoding="utf-8", errors="replace")


@dataclass
class Codebook:
    text: str  # full codebook text given to the model
    codes: list[dict] = field(default_factory=list)  # [{"code":..., "definition":...}] if tabular

    @property
    def code_names(self) -> list[str]:
        return [c["code"] for c in self.codes]

    @property
    def level_groups(self) -> dict[str, list[str]]:
        """Codes that are numbered levels of one disclosure feature (for example "Warning
        Specificity 1/2/3"). Only one level may be ticked per supporting text. A level whose
        description says "only tick if <code> is ticked" (R-A-19.3) is an add-on to that code,
        not an alternative to it, so it is left out of the group."""
        groups: dict[str, list[str]] = {}
        for c in self.codes:
            if PREREQ_RE.search(c["definition"]):
                continue
            m = re.search(r"Disclosure Feature\s*:\s*([^;]+?)\s+(\d+)\s*;", c["definition"])
            if m:
                groups.setdefault(m.group(1).strip(), []).append(c["code"])
        return {k: v for k, v in groups.items() if len(v) > 1}


def load_codebook(path: Path) -> Codebook:
    ext = path.suffix.lower()
    if ext in {".xlsx", ".xlsm", ".xls", ".csv", ".tsv"}:
        if ext == ".csv":
            df = pd.read_csv(path)
        elif ext == ".tsv":
            df = pd.read_csv(path, sep="\t")
        else:
            df = pd.read_excel(path)
        df = df.dropna(how="all")
        cols = {c.lower().strip(): c for c in df.columns}
        code_col = next((cols[k] for k in cols if k in {"code", "code name", "code_name", "label", "name"}), df.columns[0])
        codes = []
        for _, r in df.iterrows():
            name = str(r[code_col]).strip()
            if not name or name.lower() == "nan":
                continue
            rest = "; ".join(f"{c}: {r[c]}" for c in df.columns if c != code_col and pd.notna(r[c]))
            codes.append({"code": name, "definition": rest})
        text = "\n".join(f"- {c['code']}: {c['definition']}" for c in codes)
        return Codebook(text=text, codes=codes)
    # Narrative codebook (docx / pdf / md / txt). Also try to pull code names from docx tables.
    text = read_text(path)
    codes: list[dict] = []
    if ext == ".docx":
        import docx

        for t in docx.Document(str(path)).tables:
            rows = [[c.text.strip() for c in row.cells] for row in t.rows]
            if len(rows) < 2:
                continue
            header = [h.lower() for h in rows[0]]
            idx = next((i for i, h in enumerate(header) if h in {"code", "code name", "label", "name"}), None)
            if idx is None:
                continue
            for row in rows[1:]:
                if row[idx]:
                    rest = "; ".join(f"{rows[0][j]}: {v}" for j, v in enumerate(row) if j != idx and v)
                    codes.append({"code": row[idx], "definition": rest})
    return Codebook(text=text, codes=codes)


# --------------------------------------------------------------------------- #
# Sectioning
# --------------------------------------------------------------------------- #
@dataclass
class Section:
    card: str
    index: int
    heading: str
    text: str


HEADING_RE = re.compile(r"^\s{0,3}(#{1,6})\s+(.*?)\s*#*\s*$")
# Written by tools/split_combined_cards.py. When a card has these markers, they are the only
# section breaks, so a "#" line quoted inside the card text stays part of the coded text.
MARKER_RE = re.compile(r"^<<SECTION: (.*)>>\s*$")


def split_sections(card_name: str, text: str, max_chars: int) -> list[Section]:
    text = text.replace("\r\n", "\n")
    lines = text.split("\n")
    heading_re = MARKER_RE if any(MARKER_RE.match(l) for l in lines) else HEADING_RE
    blocks: list[tuple[str, list[str]]] = [("(Preamble / untitled)", [])]
    for line in lines:
        m = heading_re.match(line)
        if m:
            blocks.append((m.group(m.lastindex).strip() or "(untitled)", []))
        else:
            blocks[-1][1].append(line)

    # Fall back to paragraph chunks when the card has no headings.
    if len(blocks) == 1:
        paras = [p for p in re.split(r"\n\s*\n", text) if p.strip()]
        blocks = [("Part", [p]) for p in paras]

    sections: list[Section] = []
    for heading, lines in blocks:
        body = "\n".join(lines).strip()
        if not body:
            continue
        for k, chunk in enumerate(chunk_text(body, max_chars)):
            h = heading if k == 0 else f"{heading} (cont. {k + 1})"
            sections.append(Section(card_name, len(sections) + 1, h, chunk))

    # Merge consecutive tiny untitled paragraph parts so the model sees reasonable context.
    if sections and all(s.heading.startswith("Part") for s in sections):
        merged, buf = [], ""
        for s in sections:
            if len(buf) + len(s.text) > max_chars and buf:
                merged.append(buf)
                buf = ""
            buf = (buf + "\n\n" + s.text).strip()
        if buf:
            merged.append(buf)
        sections = [Section(card_name, i + 1, f"Part {i + 1}", t) for i, t in enumerate(merged)]
    return sections


def chunk_text(body: str, max_chars: int) -> list[str]:
    if len(body) <= max_chars:
        return [body]
    paras = re.split(r"(\n\s*\n)", body)
    chunks, buf = [], ""
    for p in paras:
        if len(buf) + len(p) > max_chars and buf.strip():
            chunks.append(buf.strip())
            buf = ""
        while len(p) > max_chars:  # a single giant paragraph
            chunks.append(p[:max_chars].strip())
            p = p[max_chars:]
        buf += p
    if buf.strip():
        chunks.append(buf.strip())
    return chunks


# --------------------------------------------------------------------------- #
# Prompting
# --------------------------------------------------------------------------- #
SYSTEM_PROMPT = (
    "You are a careful qualitative research assistant performing deductive content analysis. "
    "You apply a codebook to text exactly as the codebook defines each code. You quote supporting "
    "text verbatim from the source and never paraphrase or invent quotations."
)


def build_prompt(cb: Codebook, sec: Section) -> str:
    levels = cb.level_groups
    level_rule = ""
    if levels:
        level_rule = (
            "\n8. Level codes: each group below lists the levels of one feature. For any one supporting_text, "
            "tick only ONE level from a group, the level that fits best. Never tick two levels of the same group "
            "for the same supporting_text.\n"
            + "\n".join(f"   - {name}: {', '.join(codes)}" for name, codes in levels.items())
        )
    code_list = ""
    if cb.codes:
        code_list = (
            "\nAllowed code labels (use these exact labels):\n"
            + "\n".join(f"- {c}" for c in cb.code_names)
            + "\n"
        )
    return f"""TASK
{TASK_INSTRUCTIONS}

CODEBOOK
<<<CODEBOOK
{cb.text}
CODEBOOK>>>
{code_list}
You are now reading model card "{sec.card}", section {sec.index}: "{sec.heading}".
Read the entire section. Identify every instance where a code from the codebook applies.

Rules:
1. "supporting_text" must be copied verbatim from the section below (an exact substring), long enough to justify the code, usually one sentence or clause.
2. A code may be applied multiple times in the section, once per distinct instance.
3. The same supporting_text may receive several codes; output one entry per code.
4. Use the code label exactly as written in the codebook.
5. When a code's description says "only tick if <other code> is ticked", tick it only for supporting_text that also receives that other code.
6. Reference lists, tables and figure captions are part of the card: code them when a code applies.
7. If no code applies anywhere in the section, return an empty list.{level_rule}

SECTION TEXT
<<<SECTION
{sec.text}
SECTION>>>

Respond with JSON only, in this format:
{{"codings": [{{"code": "<code label>", "supporting_text": "<verbatim quote>", "rationale": "<one short sentence>"}}]}}"""


def parse_json(raw: str) -> list[dict] | None:
    items, _ = parse_json_ex(raw)
    return items


def parse_json_ex(raw: str) -> tuple[list[dict] | None, bool]:
    """Return (codings, truncated). codings is None when nothing usable was returned."""
    raw = raw.strip()
    raw = re.sub(r"^```(?:json)?|```$", "", raw, flags=re.M).strip()
    start, end = raw.find("{"), raw.rfind("}")
    if start == -1:
        return None, False
    if end == -1:
        end = len(raw) - 1
    try:
        obj = json.loads(raw[start : end + 1])
    except json.JSONDecodeError:
        obj = salvage_json(raw[start:])
        if obj is None:
            return None, True
    items = obj.get("codings") if isinstance(obj, dict) else None
    if not isinstance(items, list):
        return None, False
    return [i for i in items if isinstance(i, dict) and i.get("code")], bool(obj.get("_truncated"))


def salvage_json(raw: str) -> dict | None:
    """Recover the complete coding objects from output that was cut off mid-list
    (for example when a dense section exhausts max_new_tokens). Returns None when the
    output holds no complete coding, so the section is retried."""
    m = re.search(r'"codings"\s*:\s*\[', raw)
    if not m:
        return None
    dec, pos, items = json.JSONDecoder(), m.end(), []
    while True:
        while pos < len(raw) and raw[pos] in " \t\r\n,":
            pos += 1
        try:
            obj, pos = dec.raw_decode(raw, pos)
        except json.JSONDecodeError:
            break
        items.append(obj)
    return {"codings": items, "_truncated": True} if items else None


# --------------------------------------------------------------------------- #
# Backends
# --------------------------------------------------------------------------- #
class Backend:
    def generate(self, prompts: list[str]) -> list[str]:
        raise NotImplementedError


class VLLMBackend(Backend):
    def __init__(self, model: str, max_new_tokens: int, max_model_len: int, tp: int, dtype: str,
                 prefix_caching: bool = True):
        from vllm import LLM, SamplingParams

        self.llm = LLM(
            model=model,
            tensor_parallel_size=tp,
            dtype=dtype,
            max_model_len=max_model_len,
            enable_prefix_caching=prefix_caching,  # the codebook prefix is shared by every prompt
            gpu_memory_utilization=0.90,
        )
        self.params = SamplingParams(temperature=0.0, max_tokens=max_new_tokens)

    def generate(self, prompts):
        msgs = [[{"role": "system", "content": SYSTEM_PROMPT}, {"role": "user", "content": p}] for p in prompts]
        outs = self.llm.chat(msgs, self.params, use_tqdm=True)
        return [o.outputs[0].text for o in outs]


class HFBackend(Backend):
    def __init__(self, model: str, max_new_tokens: int, dtype: str):
        import torch
        from transformers import AutoModelForCausalLM, AutoTokenizer

        self.tok = AutoTokenizer.from_pretrained(model)
        torch_dtype = {"float16": torch.float16, "bfloat16": torch.bfloat16, "float32": torch.float32}.get(dtype, "auto")
        self.model = AutoModelForCausalLM.from_pretrained(model, torch_dtype=torch_dtype, device_map="auto")
        self.max_new_tokens = max_new_tokens

    def generate(self, prompts):
        import torch

        outs = []
        for p in prompts:
            msgs = [{"role": "system", "content": SYSTEM_PROMPT}, {"role": "user", "content": p}]
            ids = self.tok.apply_chat_template(msgs, add_generation_prompt=True, return_tensors="pt").to(self.model.device)
            mask = torch.ones_like(ids)
            with torch.no_grad():
                gen = self.model.generate(ids, attention_mask=mask, max_new_tokens=self.max_new_tokens,
                                          do_sample=False, pad_token_id=self.tok.eos_token_id)
            outs.append(self.tok.decode(gen[0, ids.shape[1] :], skip_special_tokens=True))
        return outs


# --------------------------------------------------------------------------- #
# Validation helpers
# --------------------------------------------------------------------------- #
def norm(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip().lower()


def quote_match(quote: str, source: str) -> tuple[str, float]:
    q, s = norm(quote), norm(source)
    if not q:
        return "empty", 0.0
    if q in s:
        return "exact", 1.0
    sm = difflib.SequenceMatcher(None, s, q, autojunk=False)
    m = sm.find_longest_match(0, len(s), 0, len(q))
    lo = max(0, m.a - m.b)
    window = s[lo : lo + len(q) + 20]
    ratio = difflib.SequenceMatcher(None, window, q, autojunk=False).ratio()
    return ("near" if ratio >= 0.85 else "not_found"), round(ratio, 3)


def resolve_code(code: str, cb: Codebook) -> tuple[str, bool]:
    if not cb.codes:
        return code.strip(), True
    lookup = {norm(c): c for c in cb.code_names}
    if norm(code) in lookup:
        return lookup[norm(code)], True
    close = difflib.get_close_matches(norm(code), list(lookup), n=1, cutoff=0.85)
    if close:
        return lookup[close[0]], True
    return code.strip(), False


def make_backend(args) -> Backend:
    if args.backend == "vllm":
        return VLLMBackend(args.model, args.max_new_tokens, args.max_model_len, args.tp, args.dtype,
                           prefix_caching=not args.no_prefix_caching)
    return HFBackend(args.model, args.max_new_tokens, args.dtype)


class ResponseCache:
    """Stores every model response in a JSONL file, keyed by model and prompt, so that a
    job that stops (time limit, preemption) resumes where it left off when resubmitted."""

    def __init__(self, path: Path, model: str):
        self.path, self.model, self.store = Path(path), model, {}
        if self.path.exists():
            for line in self.path.read_text(encoding="utf-8").splitlines():
                try:
                    rec = json.loads(line)
                    self.store[rec["key"]] = rec["raw"]
                except (json.JSONDecodeError, KeyError):
                    continue  # a partly written last line from an interrupted job

    def __len__(self):
        return len(self.store)

    def key(self, prompt: str) -> str:
        return hashlib.sha256(f"{self.model}\n{SYSTEM_PROMPT}\n{prompt}".encode()).hexdigest()

    def generate(self, backend: Backend, prompts: list[str], batch_size: int) -> list[str]:
        keys = [self.key(p) for p in prompts]
        todo = list(dict.fromkeys(k for k in keys if k not in self.store))
        by_key = {k: p for k, p in zip(keys, prompts)}
        if todo:
            print(f"Generating {len(todo)} responses ({len(prompts) - len(todo)} from cache)", flush=True)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        for b in range(0, len(todo), batch_size):
            batch = todo[b : b + batch_size]
            outs = backend.generate([by_key[k] for k in batch])
            with self.path.open("a", encoding="utf-8") as fh:
                for k, raw in zip(batch, outs):
                    self.store[k] = raw
                    fh.write(json.dumps({"key": k, "raw": raw}) + "\n")
            print(f"  {min(b + batch_size, len(todo))}/{len(todo)} done", flush=True)
        return [self.store[k] for k in keys]


PREREQ_RE = re.compile(r"only tick if (?:if )?(?:code )?([A-Z]{1,2}-[A-Z]-[\d.]+) is ticked", re.I)


def apply_prerequisite_rules(rows: list[dict], cb: Codebook) -> None:
    """Enforce codebook rules of the form "only tick if <code> is ticked" (for example
    PL-B-4.2 requires PL-B-4.1). A dependent code passes when its prerequisite was ticked
    for the same supporting text in the same section; otherwise the row is flagged."""
    rules = {}
    for c in cb.codes:
        m = PREREQ_RE.search(c["definition"])
        if m:
            rules[c["code"]] = resolve_code(m.group(1), cb)[0]
    ticked = {(r["model_card"], r["section_heading"], norm(r["supporting_text"]), r["code"]) for r in rows}
    for r in rows:
        need = rules.get(r["code"])
        if not need:
            continue
        if (r["model_card"], r["section_heading"], norm(r["supporting_text"]), need) in ticked:
            r["rule_check"] = f"ok ({need} also ticked)"
        else:
            r["rule_check"] = f"VIOLATION: {need} not ticked for this text"
            r["needs_review"] = True


def enforce_single_level(rows: list[dict], cb: Codebook) -> list[dict]:
    """Keep one level per level group for each supporting text (the level the model gave
    first) and return the removed rows, so the choice can be audited."""
    group_of = {code: name for name, codes in cb.level_groups.items() for code in codes}
    kept_by_key: dict[tuple, dict] = {}
    removed = []
    for r in rows:
        g = group_of.get(r["code"])
        if g is None:
            continue
        key = (r["model_card"], r["section_heading"], norm(r["supporting_text"]), g)
        if key in kept_by_key:
            first = kept_by_key[key]
            if r["code"] != first["code"]:
                note = f"level conflict: model also ticked {r['code']} (removed; kept {first['code']})"
                first["rule_check"] = "; ".join(x for x in [first["rule_check"], note] if x)
                first["needs_review"] = True
            r["_drop"] = True
            removed.append({**r, "removed_because": f"second level of '{g}' for the same text; kept {first['code']}"
                            if r["code"] != first["code"] else "duplicate of the same code for the same text"})
        else:
            kept_by_key[key] = r
    rows[:] = [r for r in rows if not r.pop("_drop", False)]
    for r in removed:
        r.pop("_drop", None)
    return removed


def instance_ticks(codings: pd.DataFrame, code_order: list[str]) -> pd.DataFrame:
    """One row per supporting-text instance, with a 1 under every code ticked for it."""
    if codings.empty:
        return pd.DataFrame(columns=["model_card", "section_heading", "supporting_text", "n_codes"] + code_order)
    df = codings.assign(_q=codings["supporting_text"].map(norm), tick=1)
    keys = ["model_card", "section_no", "section_heading", "_q"]
    grid = df.pivot_table(index=keys, columns="code", values="tick", aggfunc="max", fill_value=0)
    grid = grid.reindex(columns=code_order, fill_value=0)
    first_text = df.groupby(keys)["supporting_text"].first()
    out = grid.reset_index()
    out.insert(3, "supporting_text", first_text.reindex(grid.index).values)
    out.insert(4, "n_codes", grid.sum(axis=1).values)
    return out.drop(columns="_q").sort_values(["model_card", "section_no"]).reset_index(drop=True)


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--cards", required=True, type=Path, help="Folder of model cards (md/txt/docx/pdf/html)")
    ap.add_argument("--codebook", required=True, type=Path, help="Codebook file (docx/pdf/xlsx/csv/md/txt)")
    ap.add_argument("--out", default=Path("output/model_card_coding.xlsx"), type=Path)
    ap.add_argument("--backend", choices=["vllm", "hf"], default="vllm")
    ap.add_argument("--model", default="Qwen/Qwen2.5-32B-Instruct")
    ap.add_argument("--tp", type=int, default=1, help="Tensor parallel size (number of GPUs) for vLLM")
    ap.add_argument("--dtype", default="float16", help="float16 for V100 GPUs, bfloat16 for A100/H100")
    ap.add_argument("--max-section-chars", type=int, default=6000)
    ap.add_argument("--max-new-tokens", type=int, default=4096)
    ap.add_argument("--max-model-len", type=int, default=16384)
    ap.add_argument("--retries", type=int, default=2, help="Re-ask sections whose output was not valid JSON")
    ap.add_argument("--limit", type=int, default=0, help="Only process the first N cards (for testing)")
    ap.add_argument("--cards-only", nargs="*", default=[], help="Only process cards whose file name contains one of these strings")
    ap.add_argument("--no-prefix-caching", action="store_true", help="Turn off vLLM prefix caching if the GPU or vLLM version rejects it")
    ap.add_argument("--max-splits", type=int, default=2, help="How many times a truncated section may be halved and re-coded")
    ap.add_argument("--batch-size", type=int, default=64, help="Prompts per generation batch (responses are saved after each)")
    ap.add_argument("--cache", type=Path, default=None, help="Response cache file (default: <out>.cache.jsonl)")
    args = ap.parse_args(argv)

    cb = load_codebook(args.codebook)
    print(f"Codebook loaded: {len(cb.text):,} chars; {len(cb.codes)} codes parsed from tables", flush=True)

    card_files = sorted(p for p in args.cards.rglob("*") if p.suffix.lower() in CARD_EXTS and p.is_file())
    if args.cards_only:
        card_files = [p for p in card_files if any(s.lower() in p.name.lower() for s in args.cards_only)]
    if args.limit:
        card_files = card_files[: args.limit]
    if not card_files:
        sys.exit(f"No model cards found in {args.cards}")

    sections: list[Section] = []
    for f in card_files:
        sections.extend(split_sections(f.stem, read_text(f), args.max_section_chars))
    print(f"{len(card_files)} model cards -> {len(sections)} sections", flush=True)

    backend = make_backend(args)
    cache = ResponseCache(args.cache or args.out.with_suffix(".cache.jsonl"), args.model)
    print(f"Response cache: {cache.path} ({len(cache)} responses already stored)", flush=True)

    def run(units: list[Section]) -> list[tuple[list[dict] | None, bool, str]]:
        prompts = [build_prompt(cb, u) for u in units]
        raws = cache.generate(backend, prompts, args.batch_size)
        parsed = [parse_json_ex(r) for r in raws]
        for attempt in range(args.retries):
            bad = [i for i, (items, _) in enumerate(parsed) if items is None]
            if not bad:
                break
            print(f"Retry {attempt + 1}: {len(bad)} sections returned unparseable output", flush=True)
            redo = cache.generate(backend, [prompts[i] + f"\n\nReturn ONLY valid JSON. (attempt {attempt + 2})"
                                            for i in bad], args.batch_size)
            for i, r in zip(bad, redo):
                raws[i] = r
                parsed[i] = parse_json_ex(r)
        return [(items, trunc, raw) for (items, trunc), raw in zip(parsed, raws)]

    # Code every section. A section whose answer was cut off (too many codings for
    # max_new_tokens) or never parsed is split in half and coded again, so that dense
    # passages are coded in full rather than skipped.
    pending: list[Section] = list(sections)
    done: list[tuple[Section, list[dict] | None, str, str]] = []
    for depth in range(args.max_splits + 1):
        if not pending:
            break
        resplit: list[Section] = []
        for unit, (items, trunc, raw) in zip(pending, run(pending)):
            if (items is None or trunc) and depth < args.max_splits and len(unit.text) > 800:
                halves = chunk_text(unit.text, len(unit.text) // 2 + 200)
                if len(halves) < 2:  # one unbroken paragraph: cut at a sentence end
                    cut = unit.text.rfind(". ", 0, len(unit.text) // 2 + 1) + 1 or len(unit.text) // 2
                    halves = [unit.text[:cut].strip(), unit.text[cut:].strip()]
                for k, h in enumerate(halves):
                    resplit.append(Section(unit.card, unit.index, f"{unit.heading} [split {k + 1}/{len(halves)}]", h))
            else:
                status = ("FAILED - check raw output" if items is None
                          else "coded (output truncated; some codings may be missing)" if trunc
                          else "coded" if items else "no codes applied")
                done.append((unit, items, raw, status))
        if resplit:
            print(f"Splitting {len(resplit)} sub-sections from truncated or failed sections", flush=True)
        pending = resplit
    done.sort(key=lambda d: (d[0].card, d[0].index, d[0].heading))

    coding_rows, coverage_rows = [], []
    for sec, res, raw, status in done:
        coverage_rows.append(
            {
                "model_card": sec.card,
                "section_no": sec.index,
                "section_heading": sec.heading,
                "section_chars": len(sec.text),
                "n_codes_applied": len(res or []),
                "status": status,
                "section_text": sec.text[:32000],
                "raw_model_output": raw[:32000] if res is None else "",
            }
        )
        for item in res or []:
            code, in_cb = resolve_code(str(item.get("code", "")), cb)
            quote = str(item.get("supporting_text", ""))
            match, score = quote_match(quote, sec.text)
            coding_rows.append(
                {
                    "model_card": sec.card,
                    "section_no": sec.index,
                    "section_heading": sec.heading,
                    "code": code,
                    "supporting_text": quote,
                    "rationale": item.get("rationale", ""),
                    "code_in_codebook": in_cb,
                    "quote_check": match,
                    "quote_similarity": score,
                    "rule_check": "",
                    "needs_review": (match == "not_found") or (not in_cb),
                }
            )
    removed_levels = enforce_single_level(coding_rows, cb)
    apply_prerequisite_rules(coding_rows, cb)

    codings = pd.DataFrame(
        coding_rows,
        columns=["model_card", "section_no", "section_heading", "code", "supporting_text", "rationale",
                 "code_in_codebook", "quote_check", "quote_similarity", "rule_check", "needs_review"],
    )
    coverage = pd.DataFrame(coverage_rows)

    # Card x code frequency matrix ("ticks"), including codes never applied.
    all_codes = list(dict.fromkeys(cb.code_names + codings["code"].tolist()))
    freq = (
        codings.groupby(["model_card", "code"]).size().unstack(fill_value=0)
        if not codings.empty else pd.DataFrame()
    )
    freq = freq.reindex(index=[f.stem for f in card_files], columns=all_codes, fill_value=0)
    freq.index.name = "model_card"
    presence = (freq > 0).astype(int)

    run_info = pd.DataFrame(
        {
            "item": ["run_timestamp", "model", "backend", "dtype", "n_model_cards", "n_sections",
                     "n_coded_units_after_splits", "n_codings", "n_sections_failed", "n_sections_truncated",
                     "n_codings_needing_review", "n_prerequisite_rule_violations", "n_extra_level_ticks_removed", "codebook_file", "task_instructions"],
            "value": [dt.datetime.now().isoformat(timespec="seconds"), args.model, args.backend, args.dtype,
                      len(card_files), len(sections), len(coverage), len(codings),
                      int((coverage["status"].str.startswith("FAILED")).sum()),
                      int(coverage["status"].str.contains("truncated").sum()),
                      int(codings["needs_review"].sum()) if not codings.empty else 0,
                      int(codings["rule_check"].str.startswith("VIOLATION").sum()) if not codings.empty else 0,
                      len(removed_levels),
                      str(args.codebook), TASK_INSTRUCTIONS],
        }
    )

    args.out.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        codings.to_excel(xw, sheet_name="Codings", index=False)
        instance_ticks(codings, all_codes).to_excel(xw, sheet_name="Instance_Ticks", index=False)
        pd.DataFrame(removed_levels, columns=list(codings.columns) + ["removed_because"]).to_excel(
            xw, sheet_name="Removed_Level_Ticks", index=False)
        pd.DataFrame([{"level_group": k, "codes": ", ".join(v)} for k, v in cb.level_groups.items()]).to_excel(
            xw, sheet_name="Level_Groups", index=False)
        freq.to_excel(xw, sheet_name="Code_Frequency")
        presence.to_excel(xw, sheet_name="Code_Presence_0_1")
        coverage.to_excel(xw, sheet_name="Section_Coverage", index=False)
        pd.DataFrame(cb.codes or [{"code": "(narrative codebook)", "definition": cb.text}]).to_excel(
            xw, sheet_name="Codebook", index=False)
        run_info.to_excel(xw, sheet_name="Run_Info", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "B2" if ws.title.startswith("Code_") else "A2"
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(10, width + 2), 70)
                if col[0].value in {"supporting_text", "rationale", "section_text", "raw_model_output", "definition"}:
                    for c in col[1:]:
                        c.alignment = Alignment(wrap_text=True, vertical="top")
    print(f"Wrote {args.out}  ({len(codings)} codings across {len(sections)} sections)", flush=True)


if __name__ == "__main__":
    main()
