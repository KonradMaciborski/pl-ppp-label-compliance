# PL-PPP-Label-Compliance

Checking spraying advice from large language models against the labels of plant protection products. The data cover
Poland only.

The repository holds the code and data of the article *Off-Label Advice: Checking Large Language Model Pesticide
Recommendations Against a Knowledge Base of the Polish Register* (Konrad J. Maciborski, manuscript, 2026). The tag
`v1.2-submission` marks the version submitted with the manuscript.

In the name, PL stands for Poland, the only market covered, and PPP for plant protection products, such as
herbicides, fungicides and insecticides. Label compliance means that a recommendation follows the label of the
product: its crops and pests, maximum dose, growth-stage window, number of treatments, interval between treatments
and pre-harvest interval.

A language model (GLM 5.3) extracted the conditions of use from 1,663 labels into a knowledge base in which every
extracted value is recorded with the label fragments given as its evidence. A deterministic checker
(`scripts/checker.py`) compares a recommendation with the knowledge base and reports every violated condition with its
source; a value missing from the knowledge base makes the recommendation not assessable, never compliant. Four advisers
(GPT-6.1 Terra, Gemini 3.8 Flash, Llama 3.3 70B and Bielik 11B v3.2) answered 360 synthetic questions alone, with the
matching labels in their context, and through a check-and-repair loop. Exploratory analyses, added after the main
results were known, apply the loop to the answers given with labels as well, use the checker as a filter without repair,
count fully compliant answers per question, and count recommendations that contradict the adviser's own stated limit.

| Path | Content |
|---|---|
| `data/raw/2026-12-19/` | register spreadsheets downloaded from gov.pl on 19 December 2026, with checksums; index of the label PDFs; `pdf/manifest.jsonl` with the address and SHA-256 checksum of every PDF (the PDFs are not included) |
| `data/processed/` | products matched to labels, development and test split, name lists and product names from the hand reviews, products removed from the register |
| `data/extraction/` | extraction runs: pilot on 50 labels (prompts v1 to v3, GLM 5.3 and Mistral Small 4), full extraction of the labels, timing stated in words mapped to BBCH stages, disagreements with the register |
| `data/questions/` | question draft, the 360 frozen questions with their checksum, check of the T4 questions, test of the checker with an ideal adviser |
| `data/advice/` | answers of the four advisers in the three planned settings and in the exploratory setting `labels-repair`, the label sets of the setting with labels, summaries, result tables (`results-*.csv` for the planned analysis, `exploratory-*.csv` for the exploratory one) |
| `data/review/` | review sheets filled in by hand and their results, described in `data/review/README.md` |
| `scripts/` | code; every script begins with a comment on what it reads and writes |

The text of the PDFs (`data/processed/pdf-text.jsonl`) is not included either; `scripts/pdf_text.py` rebuilds it from
the PDFs. In the code and in some review sheets, `cycle-01` means the earlier study on the same register, repository
[pl-ppp-validity](https://github.com/KonradMaciborski/pl-ppp-validity).

## Replication
Python 3.11 (the results were computed with 3.11.9). On Windows set `PYTHONUTF8=1`, because the scripts print Polish
text. PyMuPDF is needed only by `pdf_text.py`.
```
python -m venv .venv
.venv/bin/python -m pip install -r requirements.txt   # on Windows: .venv\Scripts\python
```
The commands below use `python` for the interpreter of `.venv`.

### Results from the stored data
These steps call no language model and need no keys. Each script overwrites its output, which is in the repository.
```
python scripts/test_checker.py                   # tests of the checker on constructed recommendations
python scripts/extraction_validation_summary.py  # accuracy of the extraction (Table 2)
python scripts/extraction_review_summary.py      # disagreements between the extraction and the register (Section 3.4)
python scripts/oracle_check.py                   # the checker and an ideal adviser (Section 5.5)
python scripts/verdict_validation_summary.py     # validation of the verdicts (Table 6)
python scripts/results_analysis.py               # main results and tests (Tables 7 to 10, Section 6.5)
python scripts/exploratory_analysis.py           # exploratory analyses (Section 6.6, Figure 2, Supplementary Section S10)
python scripts/timing_words_summary.py           # accuracy of the timing words mapped to BBCH stages (Section 4)
python scripts/timing_words_analysis.py          # verdicts with the mapped timing words
python scripts/advice_summary.py                 # answers, verdicts, tokens and cost per adviser and setting
```
`results_analysis.py` checks every recommendation again with the knowledge base and computes the permutation tests and
the bootstrap intervals with seed 2026; `exploratory_analysis.py` uses the same functions and resamples.
`advice_summary.py` prints its summary; the stored copy is `data/advice/summary-full-2026-12-22-names.txt`.

### Full pipeline
Steps that call a model are paid. Put the keys `OPENAI_API_KEY`, `GEMINI_API_KEY` and `SHERLOCK_API_KEY` in a file
named `.env`. Sherlock (CloudFerro) is an OpenAI-compatible service that ran GLM 5.3, Mistral Small 4, Llama 3.3 70B and
Bielik 11B v3.2. A program stops before the spending of a provider, summed from the records stored in `data/`, would
cross its limit (`--budget` of `extract.py`, `LIMITS` in `advise.py`). Runs can be interrupted and continued, because
documents and questions already in the output are skipped; to repeat a stored run, give `extract.py` a new run name, or
move the stored answers of `advise.py` aside.

1. Register and labels. The register spreadsheets were downloaded by hand from
   https://www.gov.pl/web/rolnictwo/rejestr-rodkow-ochrony-roslin and
   https://www.gov.pl/web/rolnictwo/wyszukiwarka-srodkow-ochrony-roslin.
   ```
   python scripts/label_index.py data/raw/2026-12-19/label-index.json
   python scripts/label_download.py data/raw/2026-12-19/label-index.json data/raw/2026-12-19/pdf
   python scripts/pdf_text.py data/raw/2026-12-19/pdf data/processed/pdf-text.jsonl
   python scripts/label_match.py data/raw/2026-12-19 data/processed/label-match.csv
   python scripts/split.py data/raw/2026-12-19 data/processed/label-match.csv data/processed/split.csv
   ```
   The website shows only current documents. `label_index.py` reads the present pages, so skip it to keep the index of
   19 December 2026. `label_download.py` skips the files listed in `pdf/manifest.jsonl`: to download them again, move the
   stored manifest aside first and compare the checksums afterwards. A document replaced or removed since that day
   cannot be fetched in its old version.
2. Extraction. `pilot-glm` and `pilot-mistral` used prompt v1, `pilot-v2-*` prompt v2, and the remaining runs prompt v3;
   `smoke-glm` was a first test of the script on two labels. `full-docs.txt` lists the 1,666 label files sent to the full
   extraction (Cobalt and Mlecz were appended on 22 December 2026, after an error in the matching rules was fixed);
   `full_sample.py` assigns them to products and to the split and leaves out three labels of parallel-trade products,
   which gives the 1,663 labels of the knowledge base.
   ```
   python scripts/pilot_sample.py
   python scripts/extract.py pilot-v3-glm zai-org/GLM-5.3 data/extraction/pilot-docs.txt --prompt v3 --budget <USD>
   python scripts/extract.py pilot-v3-mistral mistralai/Mistral-Small-4-119B-2603 data/extraction/pilot-docs.txt --prompt v3 --budget <USD>
   python scripts/pilot_eval.py pilot-v3-glm pilot-v3-mistral
   python scripts/full_sample.py
   python scripts/extract.py full-v3-glm zai-org/GLM-5.3 data/extraction/full-docs.txt --prompt v3 --workers 6 --budget <USD>
   python scripts/extract_parts.py full-v3-glm --budget <USD>
   python scripts/extract.py full-v3-mistral mistralai/Mistral-Small-4-119B-2603 data/extraction/full-docs.txt --prompt v3 --workers 6 --budget <USD>
   python scripts/pilot_eval.py full-v3-glm full-v3-mistral --sample data/extraction/full-sample.csv --split test
   ```
3. Questions. The T6 candidates were checked by hand in a sheet before the questions were frozen.
   ```
   python scripts/questions.py data/raw/2026-12-19 data/processed/split.csv data/questions/draft-2026-12-19.csv
   python scripts/t4_check.py
   python scripts/t6_check_sheet.py
   python scripts/freeze_questions.py
   ```
4. Name lists and the checker. The draft scripts write the sheets for the hand reviews; `build_name_lists.py` reads the
   filled sheets. `removed_products.py` takes the list of products removed from the register from the database of the
   earlier study (`data/pl-ppp-validity-register.sqlite` in pl-ppp-validity).
   ```
   python scripts/name_lists_draft.py
   python scripts/name_lists2_draft.py
   python scripts/name_lists3_draft.py
   python scripts/build_name_lists.py
   python scripts/removed_products.py <path to pl-ppp-validity-register.sqlite>
   python scripts/test_checker.py
   python scripts/oracle_check.py
   ```
5. Advisers. After the hand review of the product names that the checker could not match, `repair --update` ran the
   check-and-repair loop again for the questions whose verdicts changed to a violation, keeping the other items (see
   the option in `advise.py`).
   ```
   python scripts/advise.py <gpt|gemini|llama|bielik> alone
   python scripts/advise.py <gpt|gemini|llama|bielik> labels
   python scripts/advise.py <gpt|gemini|llama|bielik> repair
   python scripts/product_names_draft.py
   python scripts/build_product_names.py
   python scripts/advise.py <gpt|gemini|llama|bielik> repair --update --ids <question ids>
   python scripts/advice_summary.py
   ```
   The exploratory setting was run after the main analysis, on the answers given with labels; the sheet of
   recommendations that contradict the adviser's own limit was generated for hand review afterwards:
   ```
   python scripts/advise.py <gpt|gemini|llama|bielik> labels-repair
   python scripts/inconsistency_sheet.py
   ```
6. Timing stated in words and the review sheets.
   ```
   python scripts/timing_words.py --budget <USD>
   python scripts/timing_words_sheet.py
   python scripts/extraction_validation_sheet.py
   python scripts/review_sheet.py
   python scripts/verdict_validation_sheet.py
   ```

## Language
The labels, the prompts, the questions and the instructions in the review sheets are in Polish. `data/review/README.md`
translates the rating scales.

## License
| Material | License |
|---|---|
| Code in `scripts/` | MIT, see `LICENSE` |
| Data of this study: knowledge base, questions, model answers, checker verdicts, review sheets and results | [CC BY-SA 4.0](https://creativecommons.org/licenses/by-sa/4.0/), see `LICENSE-DATA` |
| Register spreadsheets and the index of label documents in `data/raw/2026-12-19/`, and the list of products removed from the register | not covered; public information of the Polish ministry responsible for agriculture |
| Wording of the labels quoted in the knowledge base | not covered; the labels are published on gov.pl as part of the authorisations ([terms of use of gov.pl](https://www.gov.pl/web/gov/prawa-autorskie)) |

The label fragments are included only so that the values of the knowledge base can be traced to their source.
