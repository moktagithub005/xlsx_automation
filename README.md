# MCA Phase 1 and Phase 2 Automation

This folder contains a submission-ready automation pipeline for MCA monthly company data.

## What Phase 1 does

- Reads the monthly MCA Excel workbook
- Maps `Activity Code` to `Company Domain` and `Company Sector`
- Creates a processed workbook with classification filled as plain values
- Builds a summary workbook with:
  - class-wise counts
  - company type counts
  - company sector counts
  - company domain counts
  - basic charts for quick reporting

## Project Structure

- `src/mca_phase1.py`: main CLI script
- `src/mca_phase2.py`: AI-assisted enrichment script
- `output/`: generated files
- `.env.example`: example environment variable setup for Groq

## Run

```bash
python3 -m pip install -r requirements.txt

python3 src/mca_phase1.py \
  --input "/Users/ajaymokta2002/Downloads/MCA data automation.xlsx" \
  --output-dir output
```

### Streamlit frontend

Install dependencies and launch the app with:

```bash
python3 -m pip install -r requirements.txt
streamlit run streamlit_app.py
```

The app lets you upload an `.xlsx` MCA workbook and run Phase 1 processing, with an optional Phase 2 enrichment step when a Groq API key is provided.

You can store your Groq key in `.env` to avoid re-entering it every time:

```bash
GROQ_API_KEY=your_groq_api_key_here
```

It also shows an interactive dashboard for the processed dataset:
- counts by Class, Company Type, Sector, and Domain
- a preview of processed rows
- a company detail explorer for searching by company name
- a preview of enriched rows after Phase 2

If `python3` does not have `openpyxl` installed on your machine, use the Python interpreter where the requirements were installed.

## Phase 2 Run

Phase 2 uses a hybrid model:
- script logic for workbook handling
- Groq `llama-3.1-8b-instant` for fuzzy enrichment decisions

Set your API key in the shell first:

```bash
export GROQ_API_KEY="your_groq_api_key_here"
```

Then run a small batch:

```bash
python3 src/mca_phase2.py \
  --input "/Users/ajaymokta2002/Downloads/MCA data automation.xlsx" \
  --output-dir output \
  --limit 5 \
  --model "llama-3.1-8b-instant"
```

Or pass the API key directly at runtime without storing it in code:

```bash
python3 src/mca_phase2.py \
  --input "/Users/ajaymokta2002/Downloads/MCA data automation.xlsx" \
  --output-dir output \
  --limit 5 \
  --model "llama-3.1-8b-instant" \
  --api-key "$GROQ_API_KEY"
```

Use a small `--limit` first, validate the results, then scale up gradually.
Use `--refresh-cache` when you want to discard prior AI/search decisions and fetch fresh results.

## Output Files

- `mca_processed.xlsx`: cleaned monthly sheet with populated classification columns
- `mca_summary.xlsx`: summary tables and charts
- `run_metadata.json`: run details including detected sheets and row counts
- `mca_enriched_phase2.xlsx`: enriched workbook with confidence metadata
- `phase2_metadata.json`: details of the Phase 2 AI run
- `search_cache.json`: saved public search results for repeatable reruns
- `enrichment_cache.json`: saved model responses for repeatable reruns

## Notes

- The script auto-detects:
  - the mapping sheet containing `Activity No.` / industrial code mappings
  - the main monthly data sheet containing company records
- Phase 2 adds:
  - website enrichment
  - LinkedIn enrichment
  - CEO enrichment
  - public email extraction when visible in search results
  - Zauba result capture
  - confidence scoring
  - a `Manual Review` sheet for low-confidence rows
- For submission safety, the API key is not stored in the project files.
