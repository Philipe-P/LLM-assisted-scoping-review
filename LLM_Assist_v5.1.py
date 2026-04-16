"""
================================================================================
SCREENING TOOL — AI-ASSISTED ITERATIVE SCREENING FOR SCOPING REVIEWS — VERSION 5.1 — 16/04/2026
================================================================================

Author: Philipe P L Pereira
    Institution: Department of Veterinary Pathology, College of Veterinary Medicine
                 and Animal Science, University of São Paulo, São Paulo, Brazil.
    Manuscript: "Therapeutic immunobiologicals in veterinary medicine: a scoping
                 review. Part I - Antibodies."

Disclaimer: I, Philipe, am not a programmer nor do I have formal education in
the subject. What is seen here is only the work of a curious person who
extensively used artificial intelligence tools to solve a problem while writing
an article. With that, I declare that a large part of this program was written
by AI. There may be errors that I am unable to detect or understand.
Apparently this latest version works as proposed.


================================================================================
VERSION HISTORY
================================================================================

  V1 (base):
    - Title screening with LLM (Claude)
    - N independent rounds + inter-round kappa
    - Manual review of 10% sample
    - Automatic prompt calibration if kappa < 0.80
    - Result saved to Excel column

  V2:
    - Screening modes: title, abstract (Excel column), full PDF
    - Multiple configurable rounds per mode
    - Versioned prompt with SHA-256 hash
    - Log with timestamp in .txt file

  V3:
    - Screening mode selected FIRST (before loading data)
    - Abstract accepts PDF folder in addition to spreadsheet column
    - Navigation with back option at all configuration steps
    - Confirmation screen before starting screening
    - Visual ASCII progress bar during LLM rounds
    - Manual review with multiple independent reviewers (configurable)
    - Inter-observer kappa + consensus kappa among reviewers
    - User decides whether to accept kappa (no automatic gate)
    - Log started from the first second of the session
    - Log records all user interactions
    - Log contains detailed kappas, confusion matrices and raw CSV

  V4:
    - Configurable majority threshold by user (default 50%, accepts 60/70/80%)
    - Inclusion frequency column (_freq) generated for EACH prompt version
      (e.g.: LLM_title_v1.0, LLM_title_v1.0_freq, LLM_title_v1.1, LLM_title_v1.1_freq)
    - Result DataFrame built progressively; saved once at the end
    - Automatic PPT generation with editable process flowchart
      (saved in the same folder as the spreadsheet/program)
    - Reviewers explicitly numbered (Reviewer 1, 2, ...) in all outputs
    - Full English translation of all code, variables, comments, and strings
    - Screening modes renamed: [t] Title, [a] Abstract, [f] Full Article
    - Abstract and Full Article modes no longer re-evaluate the title
      (the title is assumed to have been screened in a prior run)

  V5:
    - MULTI-CYCLE CALIBRATION LOOP: calibration is no longer limited to a
      single cycle. After each calibration + validation round, the user can
      choose to:
        [a] Accept result and save
        [c] Calibrate again (refine criteria and run more rounds)
        [s] Save current result and exit without full acceptance
    - All calibration rounds accumulate: the combined decision matrix grows
      with each cycle (v1.0 + v1.1 + v1.2 ...) and a new non-overlapping
      10% sample is drawn for each validation cycle.
    - Each calibration cycle generates a new versioned column pair in the
      spreadsheet (e.g. LLM_title_v1.2, LLM_title_v1.2_freq).
    - The log records the kappa history across all calibration cycles.
    - Note: the PPT flowchart (beta) reflects only the last calibration cycle.

  V5.1 (current):
    Log clarity improvements for supplementary material publication:
    - Manual review log now includes article title and reviewer number for
      each decision, making the log fully traceable.
    - Confusion matrix in the log includes a plain-language legend explaining
      TP, FP, FN, TN abbreviations with reference to include/exclude decisions.
    - Raw decisions CSV is now saved as a SEPARATE file (not embedded in the
      .txt log). File name: raw_decisions_<mode>_<version>_<timestamp>.csv
    - Column "idx" renamed to "record_index" (0-based row index in the original
      spreadsheet) for clarity.
    - New column "iteration_round" distinguishes the initial 10% sample from
      each calibration round (initial_sample, calibration_1, calibration_2, ...).
    - ALL review rounds are recorded in the CSV (not just the final one), one
      row per article per round. Reviewer columns are always present for all
      configured reviewers (reviewer_1, reviewer_2, ...).
    - LLM decision saved per round reflects the model's state at the time of
      that specific review (not necessarily the final accumulated decision).

================================================================================
HOW IT WORKS — FULL EXPLANATION
================================================================================

  WHAT THIS PROGRAM DOES
  ─────────────────────
  This program implements a cooperative human-AI semi-automated protocol for
  screening scientific literature for scoping reviews or systematic reviews.
  It uses a large language model (LLM — Claude, from Anthropic) to screen
  articles according to eligibility criteria defined by the researcher, and
  validates results through human review with statistical agreement calculation
  (Cohen's kappa).

  The program solves the main bottleneck of reviews: screening hundreds or
  thousands of articles is monotonous, time-consuming and error-prone when done
  manually. With this program, the LLM does the heavy lifting and the researcher
  focuses on validating and calibrating the screening.

  The idea was also to create a workflow here inside the program to prevent the
  researcher from having to use multiple spreadsheets and documents for filters.


  PREREQUISITES
  ─────────────
  Python 3.9+, libraries:
      pip install anthropic pandas openpyxl pypdf python-pptx

  Anthropic API key configured as environment variable:
      export ANTHROPIC_API_KEY="your-key-here"   (Linux/Mac)
      set ANTHROPIC_API_KEY=your-key-here         (Windows CMD)

  SCREENING MODES
  ───────────────
  [t] TITLE: The LLM evaluates only the title of each article. Fast, but lower
      accuracy. Suitable for initial screening of large databases.
      Data source: title column in Excel spreadsheet.

  [a] ABSTRACT: The LLM evaluates only the abstract. Much more accurate than
      title alone. The title is assumed to have been screened in a prior step.
      Data source: abstract column in Excel spreadsheet, OR PDF folder
      (the program extracts the first 3000 characters of each PDF).

  [f] FULL ARTICLE: The LLM evaluates only the full article text. Most accurate,
      but slower and more expensive in API tokens. The title is assumed to have
      been screened in a prior step.
      Data source: PDF folder (the program extracts up to 8000 characters).

  STEP-BY-STEP PROTOCOL
  ─────────────────────
  1. CONFIGURATION
     The user chooses the screening mode, loads the data (spreadsheet and/or
     PDF folder), selects the relevant columns and enters the eligibility
     criteria (inclusion and exclusion). Also chooses the majority threshold
     (default: 50%, but can be 60%, 70% or 80% of rounds).
     At the end, a confirmation screen shows a summary of everything before
     starting to allow corrections.

  2. LLM SCREENING — N INDEPENDENT ROUNDS
     The LLM analyzes each article N times independently (without memory between
     calls). For title mode: 2 rounds by default. For abstract/full article: 2.
     Each round produces a decision ("include" or "exclude"), a confidence level
     ("high", "medium", "low") and a short justification.
     Model temperature is 0 (maximum reproducibility), but variations still
     occur naturally — that is exactly what multiple rounds measure.

  3. CONSENSUS BETWEEN ROUNDS
     After N rounds, the program calculates:
     a) INTER-ROUND KAPPA: Cohen's kappa between each pair of rounds
        (R1xR2, R1xR3, R2xR3, etc.). High kappa (>0.80) indicates the model
        is being consistent — its decisions do not depend on random variations
        in the generated text.
     b) FREQUENCY DISTRIBUTION: for each article, calculates the proportion of
        rounds that said "include" (e.g.: 0.6 = 60% of rounds included).
        Articles with frequency between 30–70% are "borderline" — the model
        oscillated on them.
     c) FINAL DECISION BY MAJORITY: each article receives the final decision
        based on the configured threshold:
        - threshold=50%: if >50% of rounds say "include" → INCLUDE
        - threshold=70%: if ≥70% of rounds say "include" → INCLUDE
        - In case of tie or gray zone: REVIEW (goes to human review)
        Articles marked as REVIEW are mandatorily reviewed in the next step.
     d) SPREADSHEET COLUMNS: for each prompt version (v1.0, v1.1...),
        two columns are generated:
        - LLM_{mode}_v1.0: the final decision (include/exclude/review)
        - LLM_{mode}_v1.0_freq: the inclusion frequency (0.0 to 1.0)
        The _freq column allows the researcher to filter articles with high
        certainty (freq=1.0) vs. borderline articles (freq≈0.5).

  4. INTERACTIVE MANUAL REVIEW (10% STRATIFIED SAMPLE)
     A stratified 10% sample of articles is selected for human review.
     "Stratified" means the sample includes articles from BOTH decisions
     (included AND excluded by the LLM), in proportion to the total of each
     group. This is important to detect false negatives (relevant articles that
     the LLM incorrectly excluded).
     If N_REVIEWERS > 1, each reviewer evaluates the same sample independently,
     without consulting the others. Each reviewer is identified by number
     (Reviewer 1, Reviewer 2, etc.).
     For each article presented, the reviewer types:
       y = include  |  n = exclude  |  s = skip (no decision for this article)

  5. AGREEMENT CALCULATION (HUMAN-LLM KAPPA)
     After manual review, the program calculates:
     - Kappa of each Reviewer_i vs. LLM
     - Kappa between each pair of reviewers (inter-observer)
     - Consensus kappa (majority of reviewers) vs. LLM
     Cohen's kappa measures agreement beyond chance. Scale (Landis & Koch):
       < 0.20 → slight | 0.21-0.40 → fair | 0.41-0.60 → moderate
       0.61-0.80 → substantial | 0.81-1.00 → almost perfect
     A kappa ≥ 0.80 is considered the minimum for validation of AI-assisted
     screening in the review methodology literature.

  6. CALIBRATION DECISION (USER)
     The program displays the obtained kappa and the reference threshold (0.80).
     The USER decides whether to accept the result or calibrate the prompt.
     There is no automatic gate — it is a methodological decision by the researcher.
     If kappa is above 0.80: accepting is the natural choice.
     If kappa is below 0.80: calibrating the prompt may improve it.
     If the review context allows a lower kappa: accepting is valid as long as
     justified in the Methods section.

  7. PROMPT CALIBRATION — MULTI-CYCLE LOOP (V5)
     The program shows the discordance cases (articles where human and LLM
     disagreed) and allows the user to edit the inclusion and/or exclusion
     criteria. It then runs N_ROUNDS_CALIBRATION new rounds with the updated
     prompt (new version). The new rounds are COMBINED with all previous rounds
     for the consolidated final decision. A new non-overlapping 10% sample is
     drawn and manually reviewed to validate whether kappa improved.
     After each calibration cycle, the user chooses:
       [a] Accept result and save
       [c] Calibrate again (another cycle)
       [s] Save current result and exit
     There is no limit to the number of calibration cycles. Each cycle generates
     a new versioned column pair in the spreadsheet (v1.1, v1.2, v1.3 ...).

  8. SAVING RESULTS
     - Excel spreadsheet: decision + frequency columns for each version
     - CSV (if no spreadsheet): file with pmid, title and decisions
     - Full log: all configurations, kappas, confusion matrices and raw CSV
       table with each individual decision
     - PPT with flowchart: editable process diagram for publication (beta)
       Note: PPT reflects only the last calibration cycle.

  HOW TO CITE IN THE METHODS SECTION (template)
  ──────────────────────────────────────────────
  "Screening was performed with the aid of the large language model Claude
  [version] (Anthropic), operated via Screening Tool v5 (Luz Pereira, 2026).
  The model analyzed each record in [N] independent rounds in [title/abstract/
  full text] mode, at temperature 0, and the final decision was determined by
  [threshold]% agreement between rounds (κ inter-rounds = [value]). A stratified
  sample of 10% of the records was manually reviewed by [N] reviewer(s) for
  validation of human-AI agreement (κ = [value]). [If calibrated:] The prompt
  underwent [X] calibration cycle(s) after detection of significant discordances.
  In each cycle, eligibility criteria were refined, additional LLM rounds were
  run (combined with previous rounds), and a new non-overlapping 10% sample
  was reviewed to assess agreement improvement (κ post-calibration = [value]).
  All methodological parameters, including the SHA-256 hash of each prompt
  version, are recorded in the log file generated by the program."

================================================================================
DEPENDENCIES
================================================================================
    pip install anthropic pandas openpyxl pypdf python-pptx

USAGE:
    python LLM_Assist_v5.1.py

ENVIRONMENT VARIABLE:
    ANTHROPIC_API_KEY — Anthropic API key (required)
================================================================================
"""

import os
import sys
import csv
import json
import time
import random
import hashlib
import textwrap
from datetime import datetime
from pathlib import Path
from itertools import combinations

import pandas as pd

# pypdf — required for modes that use PDF
try:
    from pypdf import PdfReader
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

# python-pptx — required for PPT flowchart generation
try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.enum.shapes import MSO_CONNECTOR_TYPE
    PPT_AVAILABLE = True
except ImportError:
    PPT_AVAILABLE = False

from anthropic import Anthropic


# ============================================================
# GLOBAL CONSTANTS
# ============================================================

LLM_MODEL               = "claude-sonnet-4-6"
TEMPERATURE             = 0           # Maximum reproducibility
MAX_TOKENS              = 400
PAUSE_BETWEEN_CALLS     = 0.8         # Seconds between API calls
THRESHOLD_KAPPA         = 0.80        # Acceptable kappa reference (substantial)
VALIDATION_PROPORTION   = 0.10        # Proportion for human validation
RANDOM_SEED             = 42

N_ROUNDS_TITLE          = 2           # Rounds for title screening
N_ROUNDS_ABSTRACT       = 2           # Rounds for abstract/full article screening
N_ROUNDS_CALIBRATION    = 2           # Extra rounds after each calibration cycle

N_REVIEWERS             = 1           # Human reviewers (configurable)
ABSTRACT_PDF_MAX_CHARS  = 3000        # Chars extracted for abstract-PDF mode
MAJORITY_THRESHOLD      = 0.5         # Default — overwritten during setup

PROMPT_VERSION          = "5.0"
LOG_FILE                = "screening_log.txt"
TERMINAL_WIDTH          = 72


# ============================================================
# INTERFACE UTILITIES (terminal)
# ============================================================

def line(char="─", n=TERMINAL_WIDTH):
    print(char * n)

def section_title(text):
    print()
    line("═")
    print(f"  {text}")
    line("═")

def subsection(text):
    print()
    line("─")
    print(f"  {text}")
    line("─")

def wrap(text, indent=2):
    prefix = " " * indent
    return textwrap.fill(str(text), width=TERMINAL_WIDTH,
                         initial_indent=prefix, subsequent_indent=prefix)

def log(message, file=LOG_FILE):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    log_line = f"[{ts}] {message}"
    print(log_line)
    with open(file, "a", encoding="utf-8") as f:
        f.write(log_line + "\n")

def log_interaction(question, answer, file=LOG_FILE):
    """Records user→program interaction in the log file (not in terminal)."""
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(file, "a", encoding="utf-8") as f:
        f.write(f"[{ts}] [INTERACTION] Question: {question}\n")
        f.write(f"[{ts}] [INTERACTION] Answer: {answer}\n")

def ask(prompt, options=None, record=True):
    while True:
        if options:
            resp = input(f"\n  {prompt} [{'/'.join(options)}]: ").strip().lower()
            if resp in options:
                if record:
                    log_interaction(prompt, resp)
                return resp
            print(f"  → Please respond with: {', '.join(options)}")
        else:
            resp = input(f"\n  {prompt}: ").strip()
            if resp:
                if record:
                    log_interaction(prompt, resp)
                return resp
            print("  → Response cannot be empty.")

def ask_optional(prompt, record=True):
    resp = input(f"\n  {prompt}: ").strip()
    if record:
        log_interaction(prompt, resp if resp else "(empty)")
    return resp

def ask_with_back(prompt, options=None):
    options_with_back = list(options) + ["v"] if options else None
    back_suffix = " | v=back"
    while True:
        if options_with_back:
            display = options_with_back[:-1]
            resp = input(
                f"\n  {prompt} [{'/'.join(display)}{back_suffix}]: "
            ).strip().lower()
            if resp in options_with_back:
                if resp != "v":
                    log_interaction(prompt, resp)
                return resp
            print(f"  → Respond with: {', '.join(display)} or 'v' to go back")
        else:
            resp = input(f"\n  {prompt} (or 'v' to go back): ").strip()
            if resp.lower() == "v":
                return "v"
            if resp:
                log_interaction(prompt, resp)
                return resp
            print("  → Cannot be empty (or 'v' to go back).")

def ask_multiline(prompt, record=True):
    print(f"\n  {prompt}")
    print("  (Type the text. Press ENTER twice to finish)\n")
    lines = []
    while True:
        input_line = input("  > ")
        if input_line == "" and lines:
            break
        lines.append(input_line)
    text = "\n".join(lines)
    if record:
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(f"[{ts}] [INTERACTION] {prompt}\n")
            f.write(f"[{ts}] [CRITERION] {text}\n")
    return text

def get_threshold():
    """
    Asks the user for the majority threshold for final decision.
    Returns float between 0.5 and 1.0.
    """
    print()
    print("  Majority threshold for final decision:")
    print("    [1] 50% — simple majority (default; most sensitive)")
    print("    [2] 60% — 60% of rounds must say 'include'")
    print("    [3] 70% — 70% of rounds must say 'include'")
    print("    [4] 80% — 80% of rounds must say 'include'")
    print("    [5] Custom value (between 0.50 and 1.00)")
    option = ask("Threshold", options=["1", "2", "3", "4", "5"])
    option_map = {"1": 0.5, "2": 0.6, "3": 0.7, "4": 0.8}
    if option in option_map:
        return option_map[option]
    # Option 5 — custom value
    while True:
        try:
            val = float(input("\n  Enter value (e.g. 0.65): ").strip())
            if 0.5 <= val <= 1.0:
                log_interaction("Custom threshold", str(val))
                return round(val, 2)
            print("  → Value must be between 0.50 and 1.00.")
        except ValueError:
            print("  → Enter a number (e.g. 0.65).")


# ============================================================
# STATISTICAL CALCULATIONS
# ============================================================

def calculate_kappa(list_a, list_b):
    """
    Calculates Cohen's kappa between two lists of binary decisions.
    Interpretation (Landis & Koch, 1977):
      <0.20 slight | 0.21-0.40 fair | 0.41-0.60 moderate
      0.61-0.80 substantial | 0.81-1.00 almost perfect
    """
    pairs = [(a, b) for a, b in zip(list_a, list_b)
             if a in ("include", "exclude") and b in ("include", "exclude")]
    if len(pairs) < 2:
        return float("nan")
    n = len(pairs)
    po = sum(1 for a, b in pairs if a == b) / n
    p_inc_a = sum(1 for a, _ in pairs if a == "include") / n
    p_inc_b = sum(1 for _, b in pairs if b == "include") / n
    pe = (p_inc_a * p_inc_b) + ((1 - p_inc_a) * (1 - p_inc_b))
    return round((po - pe) / (1 - pe), 4) if pe != 1.0 else 1.0

def interpret_kappa(k):
    if k != k:    return "undetermined (NaN)"
    if k < 0:     return "no agreement"
    if k < 0.20:  return "slight"
    if k < 0.40:  return "fair"
    if k < 0.60:  return "moderate"
    if k < 0.80:  return "substantial"
    return "almost perfect"

def frequency_distribution(decision_matrix):
    """Proportion of 'include' per article across all rounds."""
    result = {}
    for idx, decisions in enumerate(decision_matrix):
        valid = [d for d in decisions if d in ("include", "exclude")]
        if valid:
            result[idx] = round(decisions.count("include") / len(valid), 3)
        else:
            result[idx] = None
    return result

def majority_decision(decisions, threshold=0.5):
    """
    Final decision with configurable threshold.
    threshold=0.5 → simple majority (≥50% = include)
    threshold=0.7 → 70% of rounds must say 'include'
    If no threshold is reached (gray zone) → 'review'
    """
    valid = [d for d in decisions if d in ("include", "exclude")]
    if not valid:
        return "error"
    prop_inc = valid.count("include") / len(valid)
    if prop_inc >= threshold:
        return "include"
    if prop_inc <= (1.0 - threshold):
        return "exclude"
    return "review"

def calculate_confusion_matrix(human_list, llm_list):
    """TP/FP/FN/TN with 'include' as positive class."""
    tp = sum(1 for h, l in zip(human_list, llm_list) if h=="include" and l=="include")
    fp = sum(1 for h, l in zip(human_list, llm_list) if h=="exclude" and l=="include")
    fn = sum(1 for h, l in zip(human_list, llm_list) if h=="include" and l=="exclude")
    tn = sum(1 for h, l in zip(human_list, llm_list) if h=="exclude" and l=="exclude")
    return {"TP": tp, "FP": fp, "FN": fn, "TN": tn}


# ============================================================
# DATA LOADING AND PREPARATION
# ============================================================

def load_spreadsheet(path):
    """
    Reads Excel spreadsheet. Automatically detects 'deduplicate' sheet.
    Returns (DataFrame, sheet_name).
    """
    wb_path = Path(path)
    if not wb_path.exists():
        raise FileNotFoundError(f"File not found: {path}")
    xls = pd.ExcelFile(path)
    if "deduplicate" in xls.sheet_names:
        sheet   = "deduplicate"
        df_raw  = pd.read_excel(path, sheet_name=sheet, header=0)
        real_cols = df_raw.iloc[0].tolist()
        df_raw.columns = [
            str(c).strip() if str(c) != "nan" else f"_col{i}"
            for i, c in enumerate(real_cols)
        ]
        df = df_raw.iloc[1:].reset_index(drop=True)
    else:
        sheet = xls.sheet_names[0]
        df    = pd.read_excel(path, sheet_name=sheet)
    return df, sheet

def list_columns(df):
    print()
    for i, col in enumerate(df.columns):
        sample = df[col].dropna().iloc[0] if df[col].dropna().shape[0] > 0 else ""
        sample_str = str(sample)[:60].replace("\n", " ")
        print(f"  [{i:2d}] {col:<35} e.g.: {sample_str}")

def select_column(df, prompt):
    """Returns name of selected column, or None if user types 'v'."""
    list_columns(df)
    while True:
        resp = input(
            f"\n  {prompt} (number or exact name | 'v' to go back): "
        ).strip()
        if resp.lower() == "v":
            return None
        if resp.isdigit() and int(resp) < len(df.columns):
            name = df.columns[int(resp)]
            log_interaction(prompt, f"{resp} → {name}")
            return name
        if resp in df.columns:
            log_interaction(prompt, resp)
            return resp
        print("  → Column not found. Try again or 'v' to go back.")

def extract_pdf_text(pdf_path, max_chars=8000):
    if not PDF_AVAILABLE:
        return ""
    try:
        reader = PdfReader(str(pdf_path))
        text   = "\n".join(page.extract_text() or "" for page in reader.pages)
        return text[:max_chars]
    except Exception:
        return ""

def build_records_from_pdf_folder(pdf_folder, df, col_title, col_pmid,
                                   max_chars=ABSTRACT_PDF_MAX_CHARS):
    """Builds records from a PDF folder (with or without spreadsheet)."""
    folder = Path(pdf_folder)
    available_pdfs = {p.stem.lower(): p for p in folder.glob("*.pdf")}
    available_pdfs.update({p.stem.lower(): p for p in folder.glob("*.PDF")})

    records     = []
    n_found     = 0

    if df is not None:
        for idx, row in df.iterrows():
            title  = str(row.get(col_title, "")).strip()
            pmid   = str(row.get(col_pmid, "")).strip() if col_pmid else ""
            pdf_path = None
            if pmid and pmid.lower() in available_pdfs:
                pdf_path = available_pdfs[pmid.lower()]
            else:
                title_norm = "".join(
                    c for c in title.lower() if c.isalnum() or c == " "
                )[:40].strip()
                for stem, path in available_pdfs.items():
                    stem_norm = "".join(c for c in stem if c.isalnum() or c == " ")
                    if title_norm and stem_norm.startswith(title_norm[:20]):
                        pdf_path = path
                        break
            if pdf_path:
                content = extract_pdf_text(pdf_path, max_chars=max_chars)
                n_found += 1
            else:
                content = "(PDF not found — title only available)"
            records.append({"title": title, "content": content,
                             "pmid": pmid or str(idx)})
    else:
        for stem, pdf_path in sorted(available_pdfs.items()):
            content = extract_pdf_text(pdf_path, max_chars=max_chars)
            records.append({"title": stem, "content": content, "pmid": stem})
            n_found += 1

    log(f"PDFs matched/loaded: {n_found}/{len(records)} records")
    return records

def add_result_columns(df_result, stats, n_records, version_name):
    """
    Adds two columns to the DataFrame for a prompt version:
      - version_name       → final decision (include/exclude/review/error)
      - version_name_freq  → inclusion frequency (0.0 to 1.0)
    """
    n = len(df_result)
    decisions    = stats["final_decisions"][:n]
    frequencies  = [stats["distribution"].get(i) for i in range(n)]

    while len(decisions) < n:
        decisions.append("no_data")
    while len(frequencies) < n:
        frequencies.append(None)

    df_result[version_name]            = decisions
    df_result[f"{version_name}_freq"]  = frequencies
    return df_result


# ============================================================
# API COMMUNICATION
# ============================================================

def build_system_prompt(inclusion_criteria, exclusion_criteria,
                         mode, version=PROMPT_VERSION):
    mode_instructions = {
        "title":
            "Evaluate ONLY the title provided. No access to abstract or full text.",
        "abstract":
            "Evaluate ONLY the abstract provided. "
            "The title has already been screened in a previous step.",
        "full_article":
            "Evaluate ONLY the full text of the article provided. "
            "The title has already been screened in a previous step.",
    }
    return f"""You are an assistant specialized in screening scientific literature
for scoping reviews in veterinary medicine.
Prompt version: {version}

YOUR TASK:
Evaluate whether a scientific record should be INCLUDED or EXCLUDED from a
review, based on the criteria below.

SCREENING MODE:
{mode_instructions[mode]}

INCLUSION CRITERIA:
{inclusion_criteria}

EXCLUSION CRITERIA:
{exclusion_criteria}

MANDATORY INSTRUCTIONS:
- When in doubt, prefer INCLUDE (maximize sensitivity)
- Do not use external knowledge — evaluate only the text provided
- Respond EXCLUSIVELY in JSON, with no additional text, no markdown

RESPONSE FORMAT (strict JSON):
{{
  "decision": "include" or "exclude",
  "confidence": "high", "medium" or "low",
  "justification": "one short sentence explaining the decision"
}}"""

def call_llm(client, system_prompt, title, content, mode):
    """
    Calls the LLM API with mode-appropriate content.
    - title mode: sends only the title
    - abstract / full_article modes: sends only the content (abstract or full text)
    """
    if mode == "title":
        user_msg = f"TITLE: {title}"
    else:
        user_msg = f"CONTENT:\n{content}"
    try:
        resp = client.messages.create(
            model=LLM_MODEL,
            max_tokens=MAX_TOKENS,
            temperature=TEMPERATURE,
            system=system_prompt,
            messages=[{"role": "user", "content": user_msg}]
        )
        text = resp.content[0].text.strip()
        if "```" in text:
            parts = text.split("```")
            for p in parts:
                p = p.strip()
                if p.startswith("json"):
                    p = p[4:].strip()
                if p.startswith("{"):
                    text = p
                    break
        result = json.loads(text)
        assert "decision" in result
        return result
    except Exception as e:
        return {"decision": "error", "confidence": "N/A",
                "justification": f"Error: {str(e)[:80]}"}


# ============================================================
# BATCH SCREENING (multiple rounds)
# ============================================================

def progress_bar(current, total, round_num, n_rounds, width=20):
    """ASCII progress bar in-place."""
    proportion = current / max(total, 1)
    filled     = int(width * proportion)
    bar = "█" * filled + "░" * (width - filled)
    pct = int(proportion * 100)
    text = (f"  Round {round_num}/{n_rounds}: [{bar}] {pct}% "
            f"({current}/{total} articles)")
    if sys.stdout.isatty():
        print(f"\r{text}", end="", flush=True)
    else:
        if current % 10 == 0 or current == total:
            print(text)

def run_batch_screening(client, system_prompt, records, n_rounds, mode):
    """Runs N independent rounds. Returns (matrix_d, matrix_c, matrix_j)."""
    n        = len(records)
    matrix_d = [[None] * n_rounds for _ in range(n)]
    matrix_c = [[None] * n_rounds for _ in range(n)]
    matrix_j = [[None] * n_rounds for _ in range(n)]

    for round_num in range(n_rounds):
        log(f"Round {round_num+1}/{n_rounds} started ({n} records)")
        for i, rec in enumerate(records):
            res = call_llm(client, system_prompt, rec["title"], rec["content"], mode)
            matrix_d[i][round_num] = res.get("decision", "error")
            matrix_c[i][round_num] = res.get("confidence", "N/A")
            matrix_j[i][round_num] = res.get("justification", "")
            progress_bar(i + 1, n, round_num + 1, n_rounds)
            time.sleep(PAUSE_BETWEEN_CALLS)
        if sys.stdout.isatty():
            print()
        log(f"Round {round_num+1} completed.")
    return matrix_d, matrix_c, matrix_j

def calculate_round_stats(decision_matrix, n_rounds, threshold=0.5):
    """
    Calculates pairwise kappas, frequency distribution and majority decision.
    The threshold parameter is passed to majority_decision().
    """
    n_records = len(decision_matrix)
    kappas = {}
    for i in range(n_rounds):
        for j in range(i + 1, n_rounds):
            col_i = [decision_matrix[r][i] for r in range(n_records)]
            col_j = [decision_matrix[r][j] for r in range(n_records)]
            kappas[f"R{i+1}xR{j+1}"] = calculate_kappa(col_i, col_j)

    mean_kappa = round(
        sum(v for v in kappas.values() if v == v) /
        max(1, sum(1 for v in kappas.values() if v == v)), 4
    )
    dist = frequency_distribution(decision_matrix)
    final_decisions = [
        majority_decision(decision_matrix[r], threshold)
        for r in range(n_records)
    ]
    return {"kappas": kappas, "mean_kappa": mean_kappa,
            "distribution": dist, "final_decisions": final_decisions}

def print_statistics(stats, n_rounds, threshold=0.5):
    subsection("LLM Round Statistics")
    log(f"Majority threshold: {threshold*100:.0f}%")
    log(f"Mean inter-round kappa: {stats['mean_kappa']:.4f} "
        f"({interpret_kappa(stats['mean_kappa'])})")
    for pair, k in stats["kappas"].items():
        log(f"  Kappa {pair}: {k:.4f}")
    decisions = stats["final_decisions"]
    n_inc = decisions.count("include")
    n_exc = decisions.count("exclude")
    n_rev = decisions.count("review")
    n_err = decisions.count("error")
    total = len(decisions)
    log(f"Final decisions (threshold {threshold*100:.0f}%, {n_rounds} rounds):")
    log(f"  Include: {n_inc} ({n_inc/total*100:.1f}%)")
    log(f"  Exclude: {n_exc} ({n_exc/total*100:.1f}%)")
    log(f"  Review:  {n_rev} (gray zone / tie — human review)")
    log(f"  Error:   {n_err}")
    borderline = [idx for idx, prop in stats["distribution"].items()
                  if prop is not None and 0.3 < prop < 0.7]
    log(f"Borderline articles (uncertain decision): {len(borderline)}")


# ============================================================
# INTERACTIVE MANUAL REVIEW
# ============================================================

def select_stratified_sample(final_decisions, proportion, seed,
                              exclude_indices=None):
    random.seed(seed)
    if exclude_indices is None:
        exclude_indices = set()
    include_indices = [i for i, d in enumerate(final_decisions)
                       if d == "include" and i not in exclude_indices]
    exclude_idx     = [i for i, d in enumerate(final_decisions)
                       if d == "exclude" and i not in exclude_indices]
    n_inc = max(1, round(len(include_indices) * proportion))
    n_exc = max(1, round(len(exclude_idx) * proportion))
    sample = (
        random.sample(include_indices, min(n_inc, len(include_indices))) +
        random.sample(exclude_idx,     min(n_exc, len(exclude_idx)))
    )
    random.shuffle(sample)
    return sample

def interactive_manual_review(records, sample_indices, llm_decisions, mode,
                              reviewer_num=1):
    """
    Manual review for a single reviewer.
    Returns (human_decisions dict, kappa float).
    """
    print()
    print(wrap(f"  {len(sample_indices)} articles will be presented for review."))
    print()
    print("  Keys available during review:")
    print("    y = include this article")
    print("    n = exclude this article")
    print("    s = skip (do not record a decision for this article)")
    print()
    print(wrap("The LLM has already evaluated these articles — your evaluation will be compared."))
    input("\n  Press ENTER to begin...")

    human_decisions = {}
    for num, idx in enumerate(sample_indices, 1):
        rec         = records[idx]
        llm_decision = llm_decisions[idx]

        print()
        line("─")
        print(f"  Article {num}/{len(sample_indices)}")
        line("─")
        print(wrap(f"TITLE: {rec['title']}"))
        if mode != "title" and rec["content"]:
            short_content = str(rec["content"])[:600].replace("\n", " ")
            print()
            print(wrap(f"CONTENT: {short_content}..."))
        print()
        # Log the article being reviewed with reviewer number and title
        short_title = str(rec["title"])[:80]
        log(f"[REVIEW] Reviewer {reviewer_num} | Article {num}/{len(sample_indices)} "
            f"| record_index={idx} | Title: \"{short_title}\"")
        resp = ask("Decision: [y=include | n=exclude | s=skip] →",
                   options=["y", "n", "s"], record=True)
        if resp == "s":
            print("  → Skipped.")
            continue
        human_decision = "include" if resp == "y" else "exclude"
        human_decisions[idx] = human_decision
        agreed = "✓ Agreement" if human_decision == llm_decision else "✗ Disagreement"
        print(f"  → Your decision: {human_decision.upper()} | "
              f"LLM: {llm_decision.upper()} | {agreed}")

    human_list = [human_decisions[i] for i in sample_indices if i in human_decisions]
    llm_list   = [llm_decisions[i]   for i in sample_indices if i in human_decisions]
    kappa = calculate_kappa(human_list, llm_list)
    subsection("Review Result")
    agreements = sum(1 for h, l in zip(human_list, llm_list) if h == l)
    log(f"Articles reviewed: {len(human_list)}")
    log(f"Agreements: {agreements} ({agreements/max(1,len(human_list))*100:.1f}%)")
    log(f"Human-LLM kappa: {kappa:.4f} ({interpret_kappa(kappa)})")
    return human_decisions, kappa

def multi_reviewer_review(sample_indices, records, llm_decisions,
                           mode, n_reviewers):
    """
    Manual review for n_reviewers independent reviewers.
    Returns (reviewer_decisions_list, kappas_reviewer_llm, kappas_inter_reviewer, consensus_kappa).
    """
    reviewer_decisions_list = []
    kappas_reviewer_llm     = []

    for rev_num in range(1, n_reviewers + 1):
        if n_reviewers > 1:
            subsection(f"Manual Review — Reviewer {rev_num}/{n_reviewers}")
            print(wrap(f"Reviewer {rev_num}: evaluate independently, "
                       "without consulting the other reviewers."))
        else:
            subsection("Manual Review")
        decisions, kappa = interactive_manual_review(
            records, sample_indices, llm_decisions, mode,
            reviewer_num=rev_num
        )
        reviewer_decisions_list.append(decisions)
        kappas_reviewer_llm.append(kappa)

    # Inter-reviewer kappas
    kappas_inter_reviewer = {}
    if n_reviewers > 1:
        for (i, dec_i), (j, dec_j) in combinations(enumerate(reviewer_decisions_list), 2):
            common_indices = set(dec_i.keys()) & set(dec_j.keys())
            if common_indices:
                la = [dec_i[k] for k in sorted(common_indices)]
                lb = [dec_j[k] for k in sorted(common_indices)]
                kappas_inter_reviewer[(i + 1, j + 1)] = calculate_kappa(la, lb)

    # Consensus kappa (majority of reviewers) vs LLM
    if n_reviewers > 1:
        consensus = {}
        for idx in sample_indices:
            votes = [d.get(idx) for d in reviewer_decisions_list if idx in d]
            if votes:
                consensus[idx] = majority_decision(votes)
        consensus_list = [consensus[i] for i in sample_indices if i in consensus]
        llm_list_c     = [llm_decisions[i] for i in sample_indices if i in consensus]
        consensus_kappa = calculate_kappa(consensus_list, llm_list_c)
    else:
        consensus_kappa = kappas_reviewer_llm[0]

    return reviewer_decisions_list, kappas_reviewer_llm, kappas_inter_reviewer, consensus_kappa

def print_reviewer_results(kappas_reviewer_llm, kappas_inter_reviewer, n_reviewers):
    subsection("Manual Review Result — Kappa Summary")
    for i, k in enumerate(kappas_reviewer_llm, 1):
        log(f"  Reviewer {i} vs LLM: {k:.4f} ({interpret_kappa(k)})")
    if n_reviewers > 1:
        log("  --- Inter-reviewer kappa ---")
        for (i, j), k in kappas_inter_reviewer.items():
            log(f"  Reviewer {i} vs Reviewer {j}: {k:.4f} ({interpret_kappa(k)})")
        log(f"  Reference threshold: {THRESHOLD_KAPPA} "
            f"(Landis & Koch, 1977 — 'substantial')")


# ============================================================
# PROMPT CALIBRATION
# ============================================================

def calibrate_prompt(current_prompt, inclusion_criteria, exclusion_criteria,
                     mode, discordances_summary, current_version):
    subsection("Prompt Calibration")
    print(wrap("Discordance cases between reviewers and LLM:"))
    print()
    for i, case in enumerate(discordances_summary[:5], 1):
        print(f"  [{i}] {str(case['title'])[:70]}")
        print(f"       Human: {case['human']} | LLM: {case['llm']}")
        print()
    edit = ask("Do you want to edit the criteria before running more rounds?",
               options=["y", "n"])
    parts       = current_version.split(".")
    new_version = f"{parts[0]}.{int(parts[-1]) + 1}"

    if edit == "n":
        new_prompt = build_system_prompt(
            inclusion_criteria, exclusion_criteria, mode, new_version)
        return new_prompt, inclusion_criteria, exclusion_criteria, new_version

    print()
    print("  Current inclusion criteria:")
    print(wrap(inclusion_criteria, indent=4))
    edit_inc = ask("Edit INCLUSION criteria?", options=["y", "n"])
    if edit_inc == "y":
        inclusion_criteria = ask_multiline("Enter new INCLUSION criteria:")

    print()
    print("  Current exclusion criteria:")
    print(wrap(exclusion_criteria, indent=4))
    edit_exc = ask("Edit EXCLUSION criteria?", options=["y", "n"])
    if edit_exc == "y":
        exclusion_criteria = ask_multiline("Enter new EXCLUSION criteria:")

    new_prompt = build_system_prompt(
        inclusion_criteria, exclusion_criteria, mode, new_version)
    log(f"Prompt calibrated. New version: {new_version}")
    log(f"New prompt hash: {hashlib.sha256(new_prompt.encode()).hexdigest()[:12]}")
    return new_prompt, inclusion_criteria, exclusion_criteria, new_version


# ============================================================
# PPT FLOWCHART GENERATION
# ============================================================

def generate_ppt_flowchart(summary, output_folder):
    """
    Generates a PowerPoint file with a process flowchart of the executed
    protocol. Saved in output_folder as flowchart_screening_<mode>_<ts>.pptx.

    summary      — dict with execution metadata (built in main())
    output_folder — Path or str with the destination folder
    """
    if not PPT_AVAILABLE:
        log("⚠ python-pptx not installed. PPT not generated.")
        log("  To install: pip install python-pptx")
        return None

    from pptx.oxml.ns import qn

    # ── Colors ─────────────────────────────────────────────────
    BLUE_LLM  = RGBColor(0x2E, 0x75, 0xB6)
    GREEN_OK  = RGBColor(0x38, 0x86, 0x38)
    ORANGE    = RGBColor(0xC5, 0x5A, 0x11)
    PURPLE_R  = RGBColor(0x70, 0x30, 0xA0)
    YELLOW_D  = RGBColor(0xFF, 0xC0, 0x00)
    GRAY      = RGBColor(0xA0, 0xA0, 0xA0)
    WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
    BLACK     = RGBColor(0x00, 0x00, 0x00)
    GRAY_BORD = RGBColor(0x40, 0x40, 0x40)

    # ── Helpers ──────────────────────────────────────────────────
    def _add_box(slide, text_lines, x, y, w, h, fill_color,
                 text_color=None, diamond=False, bold_first=True):
        if text_color is None:
            text_color = WHITE if fill_color != YELLOW_D else BLACK
        shape_type = 4 if diamond else 5   # 4=diamond, 5=rounded_rect
        shp = slide.shapes.add_shape(
            shape_type, Inches(x), Inches(y), Inches(w), Inches(h)
        )
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill_color
        shp.line.color.rgb = GRAY_BORD
        shp.line.width = Pt(0.75)

        tf = shp.text_frame
        tf.word_wrap = True
        try:
            from pptx.enum.text import MSO_ANCHOR
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        except Exception:
            pass

        for idx_l, line_txt in enumerate(text_lines):
            p = tf.paragraphs[0] if idx_l == 0 else tf.add_paragraph()
            p.text = line_txt
            p.alignment = PP_ALIGN.CENTER
            p.font.size      = Pt(9)
            p.font.color.rgb = text_color
            if idx_l == 0 and bold_first:
                p.font.bold = True
        return shp

    def _add_line(slide, x1, y1, x2, y2, color=None, width_pt=1.5):
        if color is None:
            color = GRAY_BORD
        conn = slide.shapes.add_connector(
            MSO_CONNECTOR_TYPE.STRAIGHT,
            Inches(x1), Inches(y1), Inches(x2), Inches(y2)
        )
        conn.line.width = Pt(width_pt)
        conn.line.color.rgb = color
        try:
            ln = conn.line._ln
            tail = ln.find(qn("a:tailEnd"))
            if tail is None:
                from lxml import etree
                tail = etree.SubElement(ln, qn("a:tailEnd"))
            tail.set("type", "none")
            head = ln.find(qn("a:headEnd"))
            if head is None:
                from lxml import etree
                head = etree.SubElement(ln, qn("a:headEnd"))
            head.set("type", "arrow")
            head.set("w", "med")
            head.set("len", "med")
        except Exception:
            pass
        return conn

    def _add_label(slide, text, x, y, w=0.7, h=0.25, color=BLACK):
        txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf  = txb.text_frame
        p   = tf.paragraphs[0]
        p.text = text
        p.font.size      = Pt(8)
        p.font.color.rgb = color
        p.font.italic    = True
        p.alignment      = PP_ALIGN.CENTER
        return txb

    def kf(val):
        """Format kappa value for display."""
        if val is None:
            return "N/A"
        try:
            v = float(val)
            return f"{v:.3f}" if v == v else "N/A"
        except Exception:
            return "N/A"

    # ── Summary data ────────────────────────────────────────────
    mode         = summary.get("mode", "?")
    n_rec        = summary.get("n_records", "?")
    n_rod        = summary.get("n_rounds_initial", "?")
    k_inter      = summary.get("kappa_inter_rounds", None)
    thresh       = summary.get("majority_threshold", 0.5)
    n_inc0       = summary.get("n_inc_initial", "?")
    n_exc0       = summary.get("n_exc_initial", "?")
    n_rev0       = summary.get("n_rev_initial", "?")
    n_revs       = summary.get("n_reviewers", 1)
    k_h          = summary.get("consensus_kappa", None)
    calibrated   = summary.get("calibrated", False)
    calib_ver    = summary.get("calibration_version", "1.1")
    n_rod_c      = summary.get("n_rounds_calib", N_ROUNDS_CALIBRATION)
    k_h2         = summary.get("kappa_post_calib", None)
    n_calib_cycles = summary.get("n_calibration_cycles", 1)
    n_inc_f      = summary.get("n_inc_final", n_inc0)
    n_exc_f      = summary.get("n_exc_final", n_exc0)
    n_rev_f      = summary.get("n_rev_final", n_rev0)
    exec_date    = summary.get("date", datetime.now().strftime("%Y-%m-%d %H:%M"))

    # ── Create presentation ────────────────────────────────────
    prs = Presentation()
    prs.slide_width  = Inches(10)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]  # blank

    # ─── SLIDE 1: Cover ────────────────────────────────────────
    s1 = prs.slides.add_slide(blank_layout)
    bg = s1.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(0xF2, 0xF2, 0xF2)
    bg.line.fill.background()

    def _add_title_text(slide, text, x, y, w, h, size, bold=False, color=BLACK):
        txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf  = txb.text_frame
        tf.word_wrap = True
        p   = tf.paragraphs[0]
        p.text = text
        p.font.size      = Pt(size)
        p.font.bold      = bold
        p.font.color.rgb = color
        p.alignment      = PP_ALIGN.CENTER
        return txb

    _add_title_text(s1,
        "AI-ASSISTED SCREENING FLOWCHART",
        0.5, 1.5, 9, 1.0, 22, bold=True, color=BLUE_LLM)
    _add_title_text(s1,
        f"Protocol executed on {exec_date}",
        0.5, 2.6, 9, 0.5, 13, color=RGBColor(0x40, 0x40, 0x40))
    _add_title_text(s1,
        f"Model: {LLM_MODEL}  |  Mode: {mode}  |  "
        f"Majority threshold: {thresh*100:.0f}%  |  "
        f"Reviewers: {n_revs}",
        0.5, 3.2, 9, 0.5, 11, color=RGBColor(0x40, 0x40, 0x40))
    _add_title_text(s1,
        "Screening Tool v5.1 — Luz Pereira, FMVZ-USP",
        0.5, 6.5, 9, 0.5, 10, color=GRAY)

    # ─── SLIDE 2: Flowchart ─────────────────────────────────────
    s2 = prs.slides.add_slide(blank_layout)

    Xi, Xw = 3.3, 3.4
    Xc     = Xi + Xw / 2

    Ri, Rw = 7.4, 2.3
    Rc     = Ri + Rw / 2

    B1 = (Xi, 0.18, Xw, 0.55)
    B2 = (Xi, 0.90, Xw, 1.00)
    B3 = (Xi, 2.08, Xw, 0.62)
    B4 = (Xi, 2.88, Xw, 0.75)
    BD = (Xi, 3.82, Xw, 0.68)
    BF = (Xi, 6.40, Xw, 0.82)

    BC = (Ri, 3.82, Rw, 0.68)
    BR = (Ri, 4.72, Rw, 0.62)
    BV = (Ri, 5.52, Rw, 0.75)

    def bot(b): return (b[0]+b[2]/2, b[1]+b[3])
    def top(b): return (b[0]+b[2]/2, b[1])
    def mid_r(b): return (b[0]+b[2], b[1]+b[3]/2)
    def mid_l(b): return (b[0],      b[1]+b[3]/2)

    _add_box(s2,
        [f"Records loaded", f"N = {n_rec}"],
        *B1, BLUE_LLM)

    _add_box(s2,
        [f"LLM Screening — mode: {mode}",
         f"{n_rod} independent rounds",
         f"κ inter-rounds = {kf(k_inter)}",
         f"Threshold: {thresh*100:.0f}% of rounds"],
        *B2, BLUE_LLM)

    _add_box(s2,
        [f"LLM Result (v1.0)",
         f"Include: {n_inc0}  |  Exclude: {n_exc0}  |  Review: {n_rev0}"],
        *B3, BLUE_LLM)

    _add_box(s2,
        [f"Manual Review — {n_revs} reviewer(s)",
         f"10% stratified sample",
         f"κ human-LLM = {kf(k_h)}"],
        *B4, PURPLE_R)

    _add_box(s2,
        ["Accept result?"],
        *BD, YELLOW_D, diamond=True)

    final_color = GREEN_OK if not calibrated else (GREEN_OK if k_h2 else GRAY)
    _add_box(s2,
        ["Final Result",
         f"Include: {n_inc_f}  |  Exclude: {n_exc_f}  |  Review: {n_rev_f}"],
        *BF, final_color)

    calib_label = (f"Prompt Calibration ({n_calib_cycles} cycle(s))"
                   if n_calib_cycles > 1 else "Prompt Calibration")
    calib_color = ORANGE if calibrated else GRAY
    _add_box(s2,
        [calib_label,
         f"Last version: {calib_ver}"],
        *BC, calib_color)
    _add_box(s2,
        [f"LLM Screening — {n_rod_c} extra rounds",
         f"(combined with previous)"],
        *BR, calib_color)
    _add_box(s2,
        [f"New Manual Review (10%)",
         f"κ last cycle = {kf(k_h2)}"],
        *BV, calib_color)

    _add_line(s2, *bot(B1), *top(B2))
    _add_line(s2, *bot(B2), *top(B3))
    _add_line(s2, *bot(B3), *top(B4))
    _add_line(s2, *bot(B4), *top(BD))

    yes_color = GREEN_OK if not calibrated else GRAY
    _add_line(s2, Xc, BD[1]+BD[3], Xc, BF[1], color=yes_color, width_pt=2.0)
    _add_label(s2, "✓ Yes", Xc - 0.35, BD[1]+BD[3]+0.02)

    no_color = ORANGE if calibrated else GRAY
    _add_line(s2, BD[0]+BD[2], BD[1]+BD[3]/2,
              Ri, BC[1]+BC[3]/2, color=no_color, width_pt=2.0)
    _add_label(s2, "✗ No", BD[0]+BD[2]+0.05, BD[1]+BD[3]/2-0.15)

    _add_line(s2, *bot(BC), *top(BR), color=calib_color)
    _add_line(s2, *bot(BR), *top(BV), color=calib_color)
    _add_line(s2, Rc, BV[1]+BV[3], Xc, BF[1], color=calib_color)

    _add_label(s2,
        f"Generated by Screening Tool v5.1  |  {exec_date}  |  "
        f"Model: {LLM_MODEL}",
        0.2, 7.25, 9.6, 0.2, color=GRAY)

    ts_str      = datetime.now().strftime("%Y%m%d_%H%M%S")
    ppt_name    = f"flowchart_screening_{mode}_{ts_str}.pptx"
    ppt_path    = str(Path(output_folder) / ppt_name)
    prs.save(ppt_path)
    log(f"PPT generated: {ppt_path}")
    return ppt_path


# ============================================================
# SAVING RESULTS
# ============================================================

def save_result_spreadsheet(input_path, df_result, sheet,
                             output_path=None):
    """
    Saves df_result (which already contains all result and _freq columns).
    If output_path is not provided, creates a file with '_result' suffix.
    """
    if output_path is None:
        p = Path(input_path)
        output_path = str(p.parent / f"{p.stem}_result{p.suffix}")
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_result.to_excel(writer, sheet_name=sheet, index=False)
    log(f"Result saved to: {output_path}")
    new_cols = [c for c in df_result.columns if c.startswith("LLM_")]
    log(f"Result columns: {', '.join(new_cols)}")
    return output_path

def save_log_metadata(system_prompt, prompt_version, mode,
                       n_rounds, stats, kappas_reviewer_llm,
                       kappas_inter_reviewer, consensus_kappa,
                       threshold_kappa, passed_threshold,
                       records,
                       all_review_rounds,
                       round_kappas_llm=None,
                       n_reviewers=1, majority_threshold=0.5,
                       output_folder="."):
    """
    all_review_rounds: list of tuples
        (round_label, sample_indices, reviewer_decisions_list, llm_decisions_snapshot)
      where:
        round_label            — e.g. "initial_sample", "calibration_1", ...
        sample_indices         — list of record indices reviewed in this round
        reviewer_decisions_list — list of dicts {idx: decision} per reviewer
        llm_decisions_snapshot — list of LLM decisions at the time of this review
    """
    file = LOG_FILE

    # Use the LAST round's data for the confusion matrix (final validation round)
    last_round_label, last_sample_indices, last_rev_decisions, last_llm_decisions = \
        all_review_rounds[-1]

    subsection("Methodological Metadata (for Methods section)")
    log(f"LLM model: {LLM_MODEL}")
    log(f"Temperature: {TEMPERATURE}")
    log(f"Screening mode: {mode}")
    log(f"Prompt version: {prompt_version}")
    log(f"Prompt hash: {hashlib.sha256(system_prompt.encode()).hexdigest()[:16]}")
    log(f"Number of LLM rounds: {n_rounds}")
    log(f"Majority threshold: {majority_threshold*100:.0f}%")
    log(f"Number of human reviewers: {n_reviewers}")
    log(f"Mean kappa between LLM rounds: {stats['mean_kappa']:.4f}")
    log(f"Kappa threshold (reference): {threshold_kappa}")
    log(f"Result accepted: {'YES' if passed_threshold else 'NO'}")
    log(f"Human validation proportion: {VALIDATION_PROPORTION*100:.0f}%")
    log(f"Random seed: {RANDOM_SEED}")
    n_rounds_reviewed = sum(len(r[1]) for r in all_review_rounds)
    log(f"Total articles manually reviewed (all rounds): {n_rounds_reviewed}")

    with open(file, "a", encoding="utf-8") as f:
        f.write("\n[KAPPAS_INTER_ROUNDS_LLM]\n")
        for pair, k in stats["kappas"].items():
            f.write(f"  {pair}: {k:.4f}\n")
        f.write(f"  Mean kappa: {stats['mean_kappa']:.4f}\n")

        f.write("\n[KAPPAS_HUMAN_LLM]\n")
        for i, k in enumerate(kappas_reviewer_llm, 1):
            f.write(f"  Reviewer {i} vs LLM: {k:.4f} ({interpret_kappa(k)})\n")
        if n_reviewers > 1:
            f.write(f"  Consensus kappa vs LLM: {consensus_kappa:.4f} "
                    f"({interpret_kappa(consensus_kappa)})\n")

        if n_reviewers > 1:
            f.write("\n[KAPPAS_INTER_REVIEWERS]\n")
            for (i, j), k in kappas_inter_reviewer.items():
                f.write(f"  Reviewer {i} vs Reviewer {j}: {k:.4f} "
                        f"({interpret_kappa(k)})\n")

        # Confusion matrix uses the last (final) validation round
        for rev_num, dec_obs in enumerate(last_rev_decisions, 1):
            human_list = [dec_obs[i] for i in last_sample_indices if i in dec_obs]
            llm_list   = [last_llm_decisions[i]
                          for i in last_sample_indices if i in dec_obs]
            if human_list:
                mc   = calculate_confusion_matrix(human_list, llm_list)
                prec = mc["TP"] / max(1, mc["TP"] + mc["FP"])
                rec  = mc["TP"] / max(1, mc["TP"] + mc["FN"])
                f1   = 2 * prec * rec / max(1e-9, prec + rec)
                f.write(f"\n[CONFUSION_MATRIX] Reviewer {rev_num} vs LLM"
                        f" ({last_round_label})\n")
                f.write(f"  Legend: 'Positive' class = include decision\n")
                f.write(f"    TP (True Positive)  — Human: include | LLM: include"
                        f"  (correct inclusion)\n")
                f.write(f"    FP (False Positive) — Human: exclude | LLM: include"
                        f"  (LLM over-included)\n")
                f.write(f"    FN (False Negative) — Human: include | LLM: exclude"
                        f"  (LLM missed inclusion)\n")
                f.write(f"    TN (True Negative)  — Human: exclude | LLM: exclude"
                        f"  (correct exclusion)\n")
                f.write(f"             LLM=include  LLM=exclude\n")
                f.write(f"  H=include  TP={mc['TP']:6d}     FN={mc['FN']:6d}\n")
                f.write(f"  H=exclude  FP={mc['FP']:6d}     TN={mc['TN']:6d}\n")
                f.write(f"  Precision: {prec:.3f} | Recall: {rec:.3f} | F1: {f1:.3f}\n")

    # ── Save raw decisions as a separate CSV file (not embedded in log) ──
    ts_str   = datetime.now().strftime("%Y%m%d_%H%M%S")
    csv_name = f"raw_decisions_{mode}_v{prompt_version}_{ts_str}.csv"
    csv_path = str(Path(output_folder) / csv_name)

    with open(csv_path, "w", newline="", encoding="utf-8") as csv_file:
        header = (["record_index", "pmid", "title", "iteration_round",
                   "llm_decision"] +
                  [f"reviewer_{i+1}" for i in range(n_reviewers)])
        cw = csv.writer(csv_file, quoting=csv.QUOTE_MINIMAL)
        cw.writerow(header)
        for round_label, sample_indices, reviewer_decisions_list, llm_snap in \
                all_review_rounds:
            for idx in sorted(sample_indices):
                pmid  = records[idx].get("pmid", "")  if idx < len(records) else ""
                title = records[idx].get("title", "") if idx < len(records) else ""
                d_llm = llm_snap[idx] if idx < len(llm_snap) else ""
                row   = [idx, pmid, title, round_label, d_llm]
                for dec_obs in reviewer_decisions_list:
                    row.append(dec_obs.get(idx, "skipped"))
                cw.writerow(row)

    log(f"Raw decisions CSV saved to: {csv_path}")
    log(f"  Columns: record_index (0-based row in original spreadsheet), "
        f"pmid, title, iteration_round, llm_decision, "
        f"{', '.join(f'reviewer_{i+1}' for i in range(n_reviewers))}")


# ============================================================
# MAIN FUNCTION — FLOW ORCHESTRATION
# ============================================================

def main():
    # LOG FROM THE START
    ts_start = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(f"\n{'='*72}\n")
        f.write(f"NEW SESSION STARTED: {ts_start}\n")
        f.write(f"Version: LLM_Assist_V_5.1\n")
        f.write(f"{'='*72}\n")

    section_title("SCREENING TOOL v5 — AI-ASSISTED ITERATIVE SCREENING")
    print(wrap("Literature screening for scoping reviews with iterative "
               "human-AI calibration."))
    print(wrap(f"Log being saved to: {LOG_FILE}"))

    # ── API ──────────────────────────────────────────────────────
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        print(wrap("ERROR: ANTHROPIC_API_KEY not found."))
        print(wrap("Configure with: export ANTHROPIC_API_KEY='your-key'"))
        sys.exit(1)
    client = Anthropic(api_key=api_key)
    log("Anthropic client initialized.")

    # ── State variables ─────────────────────────────────────────
    mode = abstract_source = df = sheet = path = None
    col_title = col_abstract = pdf_folder = col_pmid = None
    inclusion_criteria = exclusion_criteria = None
    majority_threshold = MAJORITY_THRESHOLD

    # ── CONFIGURATION LOOP ──────────────────────────────────────
    needs_pdf: bool = False
    restart = True
    while restart:
        restart = False

        # ── 1. Screening mode ───────────────────────────────────
        subsection("1. Screening Mode")
        print()
        print("  [t] Title        — uses only the title of each article")
        print("  [a] Abstract     — uses only the abstract of each article")
        print("  [f] Full Article — uses the full text of each article (PDFs)")
        print()
        mode_option = ask("Screening mode", options=["t", "a", "f"])
        mode_map    = {"t": "title", "a": "abstract", "f": "full_article"}
        mode        = mode_map[mode_option]
        n_rounds    = N_ROUNDS_TITLE if mode == "title" else N_ROUNDS_ABSTRACT
        log(f"Mode: {mode} | Initial rounds: {n_rounds}")

        # ── 1b. Majority threshold ──────────────────────────────
        subsection("1b. Majority Decision Threshold")
        majority_threshold = get_threshold()
        log(f"Majority threshold: {majority_threshold*100:.0f}%")

        # ── 2. Abstract source (if mode=abstract) ───────────────
        abstract_source = "column"
        if mode == "abstract":
            print()
            print("  Abstract source:")
            print("    [c] Spreadsheet column")
            print(f"    [p] PDF folder (first {ABSTRACT_PDF_MAX_CHARS} chars)")
            resp_source = ask_with_back("Abstract source", options=["c", "p"])
            if resp_source == "v":
                restart = True
                continue
            abstract_source = "column" if resp_source == "c" else "pdf"
            log(f"Abstract source: {abstract_source}")

        # ── 3. Check pypdf ─────────────────────────────────────
        needs_pdf = (mode == "full_article") or (mode == "abstract" and abstract_source == "pdf")
        if needs_pdf and not PDF_AVAILABLE:
            print(wrap("ERROR: pypdf not installed. Run: pip install pypdf"))
            sys.exit(1)

        # ── 4. Load data ────────────────────────────────────────
        subsection("2. Data Loading")
        pdf_folder = None

        if needs_pdf:
            while True:
                resp_folder = ask_with_back("Path to the PDF folder")
                if resp_folder == "v":
                    restart = True
                    break
                if Path(resp_folder).is_dir():
                    pdf_folder = resp_folder
                    log(f"PDF folder: {pdf_folder}")
                    print(wrap("✓ Folder found."))
                    break
                print(wrap(f"  Folder not found: {resp_folder}"))
            if restart:
                continue

        df = sheet = path = None
        if mode == "title" or (mode == "abstract" and abstract_source == "column"):
            while True:
                resp_path = ask_with_back("Path to the Excel spreadsheet")
                if resp_path == "v":
                    restart = True
                    break
                try:
                    df, sheet = load_spreadsheet(resp_path)
                    path = resp_path
                    log(f"Spreadsheet: {path} | Sheet: {sheet} | {len(df)} records")
                    print(wrap(f"✓ {len(df)} records loaded from sheet '{sheet}'"))
                    break
                except FileNotFoundError as e:
                    print(wrap(f"  Error: {e}"))
                except Exception as e:
                    print(wrap(f"  Error reading spreadsheet: {e}"))
            if restart:
                continue
        else:
            resp_use = ask(
                "Use spreadsheet for additional metadata (PMID, title)?",
                options=["y", "n"]
            )
            if resp_use == "y":
                while True:
                    resp_path = ask_with_back("Path to the Excel spreadsheet")
                    if resp_path == "v":
                        break
                    try:
                        df, sheet = load_spreadsheet(resp_path)
                        path = resp_path
                        log(f"Spreadsheet: {path} | {len(df)} records")
                        print(wrap(f"✓ {len(df)} records loaded"))
                        break
                    except FileNotFoundError as e:
                        print(wrap(f"  Error: {e}"))
                    except Exception as e:
                        print(wrap(f"  Error reading spreadsheet: {e}"))

        # ── 5. Select columns (if spreadsheet available) ────────
        col_title = col_abstract = col_pmid = None
        if df is not None:
            col_pmid = next((c for c in df.columns if "pmid" in c.lower()), None)
            print(wrap("Select the column containing the TITLES:"))
            while True:
                col_title = select_column(df, "TITLE column")
                if col_title is None:
                    restart = True
                    break
                break
            if restart:
                continue
            if mode == "abstract" and abstract_source == "column":
                print(wrap("Select the column containing the ABSTRACTS:"))
                while True:
                    col_abstract = select_column(df, "ABSTRACT column")
                    if col_abstract is None:
                        restart = True
                        break
                    break
                if restart:
                    continue

        # ── 6. Eligibility criteria ─────────────────────────────
        subsection("3. Eligibility Criteria")
        print(wrap("You can paste directly from your review protocol."))
        inclusion_criteria = ask_multiline(
            "INCLUSION CRITERIA (what should be included?):")
        exclusion_criteria = ask_multiline(
            "EXCLUSION CRITERIA (what should be excluded?):")

        # ── 7. Confirmation ────────────────────────────────────
        subsection("4. Confirmation")
        print()
        print(f"  Mode              : {mode}")
        if mode == "abstract":
            print(f"  Abstract source   : {abstract_source}")
        if path:
            print(f"  Spreadsheet       : {path}")
        if col_title:
            print(f"  Title column      : {col_title}")
        if col_abstract:
            print(f"  Abstract column   : {col_abstract}")
        if pdf_folder:
            print(f"  PDF folder        : {pdf_folder}")
        if df is not None:
            print(f"  Records           : {len(df)}")
        print(f"  LLM rounds        : {n_rounds}")
        print(f"  Majority threshold: {majority_threshold*100:.0f}%")
        print(f"  Reviewers         : {N_REVIEWERS}")
        print()
        print("  Inclusion criteria (first lines):")
        for ln in inclusion_criteria.splitlines()[:3]:
            print(f"    {ln}")
        print("  Exclusion criteria (first lines):")
        for ln in exclusion_criteria.splitlines()[:3]:
            print(f"    {ln}")
        print()
        confirm = ask("Confirm and start?", options=["y", "v"])
        if confirm == "v":
            restart = True
            continue

    # ── Prepare records ─────────────────────────────────────────
    log("Preparing records for screening...")
    if needs_pdf:
        max_c = ABSTRACT_PDF_MAX_CHARS if (
            mode == "abstract" and abstract_source == "pdf") else 8000
        records = build_records_from_pdf_folder(
            pdf_folder, df, col_title, col_pmid, max_chars=max_c)
    else:
        records = []
        assert df is not None
        for idx, row in df.iterrows():
            title   = str(row.get(col_title, "")).strip()
            content = ""
            if mode == "abstract":
                content = str(row.get(col_abstract, "")).strip()
                if content in ("", "nan", "NaN"):
                    content = "(abstract not available)"
            pmid = str(row.get(col_pmid, idx)) if col_pmid else str(idx)
            records.append({"title": title, "content": content, "pmid": pmid})
    log(f"Records prepared: {len(records)}")

    # ── Initial prompt ──────────────────────────────────────────
    current_version = PROMPT_VERSION
    current_prompt  = build_system_prompt(
        inclusion_criteria, exclusion_criteria, mode, current_version)
    log(f"Initial prompt hash: {hashlib.sha256(current_prompt.encode()).hexdigest()[:12]}")

    # ── Result DataFrame (built progressively) ──────────────────
    df_result = df.copy() if df is not None else pd.DataFrame(
        [{"pmid": r["pmid"], "title": r["title"]} for r in records]
    )

    # ── PPT summary (filled throughout execution) ────────────────
    ppt_summary = {
        "date":               ts_start,
        "mode":               mode,
        "n_records":          len(records),
        "majority_threshold": majority_threshold,
        "n_rounds_initial":   n_rounds,
        "n_reviewers":        N_REVIEWERS,
        "calibrated":         False,
        "n_calibration_cycles": 0,
    }

    # ────────────────────────────────────────────────────────────
    # STEP 5: LLM Screening — initial round
    # ────────────────────────────────────────────────────────────
    subsection(f"5. LLM Screening — {n_rounds} rounds (mode: {mode})")
    print(wrap(f"The LLM will analyze {len(records)} records in {n_rounds} "
               "independent rounds."))
    input("\n  Press ENTER to start screening...")

    matrix_d, matrix_c, matrix_j = run_batch_screening(
        client, current_prompt, records, n_rounds, mode)

    stats = calculate_round_stats(matrix_d, n_rounds, majority_threshold)
    print_statistics(stats, n_rounds, majority_threshold)
    current_decisions = stats["final_decisions"]

    # Add v1.0 and v1.0_freq columns to df_result
    version_name = f"LLM_{mode}_v{current_version}"
    df_result = add_result_columns(df_result, stats, len(records), version_name)
    log(f"Columns added to result: {version_name}, {version_name}_freq")

    # Update PPT summary
    ppt_summary.update({
        "kappa_inter_rounds": stats["mean_kappa"],
        "n_inc_initial": current_decisions.count("include"),
        "n_exc_initial": current_decisions.count("exclude"),
        "n_rev_initial": current_decisions.count("review"),
    })

    # ────────────────────────────────────────────────────────────
    # STEP 6: Manual review — Sample 1
    # ────────────────────────────────────────────────────────────
    subsection("6. Manual Review — Sample 1 (10%)")
    sample_indices_1 = select_stratified_sample(
        current_decisions, VALIDATION_PROPORTION, RANDOM_SEED)
    log(f"Sample 1 selected: {len(sample_indices_1)} articles")

    rev_decisions_1, kappas_llm_1, kappas_inter_1, consensus_kappa_1 = \
        multi_reviewer_review(
            sample_indices_1, records, current_decisions, mode, N_REVIEWERS)

    # Track all review rounds for the raw decisions CSV
    all_review_rounds = [
        ("initial_sample", sample_indices_1, rev_decisions_1, current_decisions[:])
    ]

    print_reviewer_results(kappas_llm_1, kappas_inter_1, N_REVIEWERS)
    kappa_display_1    = consensus_kappa_1 if N_REVIEWERS > 1 else kappas_llm_1[0]
    human_decisions_1  = rev_decisions_1[0]

    ppt_summary["consensus_kappa"] = kappa_display_1

    # ────────────────────────────────────────────────────────────
    # STEP 7: User decides on calibration
    # ────────────────────────────────────────────────────────────
    subsection("7. Kappa Evaluation and Calibration Decision")
    print()
    print(wrap(f"Current kappa: {kappa_display_1:.4f} "
               f"({interpret_kappa(kappa_display_1)})"))
    print(wrap(f"Reference threshold: {THRESHOLD_KAPPA} "
               f"(Landis & Koch, 1977 — 'substantial')"))
    print()
    accept_1           = ask(
        "Accept this result and proceed without calibration?", options=["y", "n"])
    passed_threshold_1 = (accept_1 == "y")
    log(f"Kappa sample 1: {kappa_display_1:.4f} | Accepted: {passed_threshold_1}")

    # Defaults for the path without calibration
    final_kappa           = kappa_display_1
    final_kappas_llm      = kappas_llm_1
    final_kappas_inter    = kappas_inter_1
    total_rounds          = n_rounds
    passed_threshold_final = passed_threshold_1

    if not passed_threshold_1:
        # ────────────────────────────────────────────────────────
        # MULTI-CYCLE CALIBRATION LOOP (V5)
        # Each iteration: calibrate criteria → run extra rounds →
        # draw new non-overlapping sample → review → decide again.
        # ────────────────────────────────────────────────────────
        ppt_summary["calibrated"] = True

        # Accumulate all rounds progressively across cycles
        combined_matrix    = [row[:] for row in matrix_d]   # copy of initial matrix
        total_rounds       = n_rounds

        # Track all sample indices used so far (to avoid repetition)
        used_sample_indices = set(sample_indices_1)

        # Current kappa and human decisions start from sample 1
        current_kappa_display  = kappa_display_1
        current_human_decisions = human_decisions_1
        last_sample_indices    = sample_indices_1

        calibration_count = 0
        kappa_history     = [kappa_display_1]   # log kappa at each cycle

        while True:
            calibration_count += 1
            log(f"Starting calibration cycle {calibration_count}. "
                f"Current kappa: {current_kappa_display:.4f}")

            # ── 8. Calibrate prompt ──────────────────────────────
            subsection(f"8. Prompt Calibration — Cycle {calibration_count}")
            discordances = [
                {"title": records[i]["title"],
                 "human": current_human_decisions.get(i, "not reviewed"),
                 "llm":   current_decisions[i]}
                for i in last_sample_indices
                if i in current_human_decisions
                and current_human_decisions[i] != current_decisions[i]
            ]
            current_prompt, inclusion_criteria, exclusion_criteria, current_version = \
                calibrate_prompt(current_prompt, inclusion_criteria, exclusion_criteria,
                                 mode, discordances, current_version)

            ppt_summary["calibration_version"] = current_version
            ppt_summary["n_calibration_cycles"] = calibration_count

            # ── 9. Run extra rounds ──────────────────────────────
            subsection(f"9. LLM Screening — Calibration Cycle {calibration_count} "
                       f"({N_ROUNDS_CALIBRATION} extra rounds)")
            input(f"\n  Press ENTER to run {N_ROUNDS_CALIBRATION} more rounds "
                  f"with prompt version {current_version}...")

            matrix_d2, _, _ = run_batch_screening(
                client, current_prompt, records, N_ROUNDS_CALIBRATION, mode)

            total_rounds    += N_ROUNDS_CALIBRATION
            combined_matrix  = [combined_matrix[i] + matrix_d2[i]
                                 for i in range(len(records))]
            stats            = calculate_round_stats(
                combined_matrix, total_rounds, majority_threshold)
            print_statistics(stats, total_rounds, majority_threshold)
            current_decisions = stats["final_decisions"]

            # Add new versioned columns to spreadsheet
            version_name_new = f"LLM_{mode}_v{current_version}"
            df_result = add_result_columns(
                df_result, stats, len(records), version_name_new)
            log(f"Columns added: {version_name_new}, {version_name_new}_freq")

            # Update PPT with total extra rounds across all cycles
            ppt_summary["n_rounds_calib"] = total_rounds - n_rounds

            # ── 10. Draw new non-overlapping sample ──────────────
            subsection(f"10. Manual Review — Calibration Sample {calibration_count} "
                       f"(10%, non-overlapping)")
            last_sample_indices = select_stratified_sample(
                current_decisions,
                VALIDATION_PROPORTION,
                RANDOM_SEED + calibration_count,
                exclude_indices=used_sample_indices
            )
            used_sample_indices.update(last_sample_indices)
            log(f"Calibration sample {calibration_count}: "
                f"{len(last_sample_indices)} articles drawn | "
                f"Total articles reviewed so far: {len(used_sample_indices)}")

            rev_decisions_c, kappas_llm_c, kappas_inter_c, consensus_kappa_c = \
                multi_reviewer_review(
                    last_sample_indices, records, current_decisions, mode, N_REVIEWERS)
            print_reviewer_results(kappas_llm_c, kappas_inter_c, N_REVIEWERS)

            # Record this calibration round for the raw decisions CSV
            all_review_rounds.append((
                f"calibration_{calibration_count}",
                last_sample_indices,
                rev_decisions_c,
                current_decisions[:]
            ))

            current_kappa_display  = (consensus_kappa_c if N_REVIEWERS > 1
                                      else kappas_llm_c[0])
            current_human_decisions = rev_decisions_c[0]
            kappa_history.append(current_kappa_display)

            ppt_summary["kappa_post_calib"] = current_kappa_display

            # ── 11. Show kappa history and ask what to do ─────────
            subsection(f"11. Post-Calibration Evaluation — Cycle {calibration_count}")
            print()
            print(wrap(f"Kappa after cycle {calibration_count}: "
                       f"{current_kappa_display:.4f} "
                       f"({interpret_kappa(current_kappa_display)})"))
            print(wrap(f"Initial kappa (sample 1): {kappa_display_1:.4f} | "
                       f"Reference threshold: {THRESHOLD_KAPPA}"))
            print()
            print(wrap("Kappa history: " +
                       " → ".join(f"{k:.4f}" for k in kappa_history)))
            log(f"Kappa history so far: {kappa_history}")
            print()
            print("  What do you want to do?")
            print("    [a] Accept result and save")
            print("    [c] Calibrate again (refine criteria, run more rounds)")
            print("    [s] Save current result and exit without full acceptance")
            print()

            action = ask("Choose", options=["a", "c", "s"])
            log(f"Post-calibration cycle {calibration_count} decision: {action}")

            if action == "a":
                passed_threshold_final = True
                final_kappa           = current_kappa_display
                final_kappas_llm      = kappas_llm_c
                final_kappas_inter    = kappas_inter_c
                log(f"User accepted result after {calibration_count} calibration cycle(s).")
                break

            elif action == "s":
                passed_threshold_final = False
                final_kappa           = current_kappa_display
                final_kappas_llm      = kappas_llm_c
                final_kappas_inter    = kappas_inter_c
                log(f"User chose to save result after {calibration_count} cycle(s) "
                    f"without formal acceptance (kappa={current_kappa_display:.4f}).")
                break

            else:  # action == "c" — continue loop
                log(f"User requested another calibration cycle.")
                continue

    else:
        log(f"✓ User accepted kappa {kappa_display_1:.4f} without calibration.")

    # Update PPT summary with final results
    ppt_summary.update({
        "n_inc_final": current_decisions.count("include"),
        "n_exc_final": current_decisions.count("exclude"),
        "n_rev_final": current_decisions.count("review"),
    })

    # ────────────────────────────────────────────────────────────
    # STEP 12: Save results
    # ────────────────────────────────────────────────────────────
    subsection("12. Saving Results")

    output_folder = str(Path(path).parent) if path else "."

    if path:
        output_path_resp = ask_optional(
            "Output Excel file path (ENTER for default)")
        output_path = output_path_resp if output_path_resp else None
        final_file = save_result_spreadsheet(
            path, df_result, sheet, output_path)
    else:
        csv_name = f"screening_result_{mode}_{current_version}.csv"
        output_path_resp = ask_optional(
            f"Output CSV path (ENTER for '{csv_name}')")
        final_file = output_path_resp if output_path_resp else csv_name
        df_result.to_csv(final_file, index=False, encoding="utf-8")
        log(f"Result saved to: {final_file}")

    # ────────────────────────────────────────────────────────────
    # STEP 13: Log metadata
    # ────────────────────────────────────────────────────────────
    save_log_metadata(
        current_prompt, current_version, mode,
        total_rounds, stats,
        kappas_reviewer_llm   = final_kappas_llm,
        kappas_inter_reviewer = final_kappas_inter,
        consensus_kappa       = final_kappa,
        threshold_kappa       = THRESHOLD_KAPPA,
        passed_threshold      = passed_threshold_final,
        records               = records,
        all_review_rounds     = all_review_rounds,
        round_kappas_llm      = stats["kappas"],
        n_reviewers           = N_REVIEWERS,
        majority_threshold    = majority_threshold,
        output_folder         = output_folder,
    )

    # ────────────────────────────────────────────────────────────
    # STEP 14: Generate PPT
    # ────────────────────────────────────────────────────────────
    subsection("13. Generating PPT Flowchart")
    ppt_path = generate_ppt_flowchart(ppt_summary, output_folder)

    # ────────────────────────────────────────────────────────────
    # FINAL SUMMARY
    # ────────────────────────────────────────────────────────────
    section_title("SCREENING COMPLETE")
    n_inc = current_decisions.count("include")
    n_exc = current_decisions.count("exclude")
    n_rev = current_decisions.count("review")
    print(wrap(f"Result: {n_inc} included | {n_exc} excluded | "
               f"{n_rev} for review"))
    print(wrap(f"Final human-LLM kappa: {final_kappa:.4f} "
               f"({interpret_kappa(final_kappa)})"))
    print(wrap(f"Spreadsheet/CSV: {final_file}"))
    if ppt_path:
        print(wrap(f"Flowchart PPT: {ppt_path}"))
    print(wrap(f"Full log: {LOG_FILE}"))
    print()
    print(wrap("Next steps:"))
    print(wrap("  → Review articles marked as 'review'"))
    print(wrap("  → Filter by the _freq column to see articles with higher certainty"))
    print(wrap("  → Use the PPT and log to write the Methods section"))


# ============================================================
# ENTRY POINT
# ============================================================

if __name__ == "__main__":
    main()
