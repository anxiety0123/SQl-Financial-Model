# SQL-Native Financial Model v2

Multi-company financial model — no Excel spreadsheet modeling required.
Capital IQ → SQL → Forecast → AI update → Excel output.

---

## Folder structure per company

```
inputs/
└── NVDA/
    ├── financials.xls     ← Capital IQ export (all tabs)
    ├── 10q.pdf            ← Latest 10-Q/10-K
    └── assumptions.xlsx   ← Auto-created after seed, EDIT THIS to adjust assumptions

outputs/
└── NVDA/
    └── model.xlsx         ← Auto-generated forecast output (overwritten each run)
```

---

## Quick start (any company)

```bash
# 1. Setup (once)
python -m venv .venv
.venv\Scripts\activate          # Windows
pip install -r requirements.txt
ollama pull deepseek-r1:14b     # local AI

# 2. Initialize DB (once)
python main.py init

# 3. For each new company
python main.py capitaliq --ticker NVDA    # import Capital IQ file
python main.py seed      --ticker NVDA    # seed assumptions + create Excel file

# 4. Edit assumptions if needed
# Open inputs/NVDA/assumptions.xlsx, change any values, save

# 5. Run the model (auto-reads Excel assumptions)
python main.py model --ticker NVDA

# 6. Update from 10-Q
python main.py update --ticker NVDA

# 7. Run ALL companies at once
python main.py model --all
```

---

## Commands

| Command | Description |
|---------|-------------|
| `python main.py init` | Create database |
| `python main.py capitaliq --ticker X` | Import Capital IQ file |
| `python main.py factset --ticker X` | Import 3 FactSet files |
| `python main.py seed --ticker X` | Seed assumptions + create Excel file |
| `python main.py model --ticker X` | Run forecast, generate Excel output |
| `python main.py model --all` | Run ALL companies |
| `python main.py update --ticker X` | AI reads 10-Q, updates assumptions, re-runs model |
| `python main.py query --ticker X` | Print DB summary |
| `python main.py companies` | List all companies in DB |

---

## Adjusting assumptions

After running `seed`, open `inputs/TICKER/assumptions.xlsx`.
Change any value in column B, save the file.
Next time you run `python main.py model --ticker X`, changes are auto-detected.

The AI also updates this file after reading a 10-Q — yellow cells = AI-updated guidance.

---

## AI backends

```bash
python main.py update --ticker NVDA --backend ollama --llm-model deepseek-r1:14b
python main.py update --ticker NVDA --backend anthropic
python main.py update --ticker NVDA --backend deepseek   # needs DEEPSEEK_API_KEY
python main.py update --ticker NVDA --backend groq        # needs GROQ_API_KEY
```

## Adding analyst notes

```bash
python main.py update --ticker NVDA --notes "I think data center demand is underestimated. Blackwell ramp is faster than guidance suggests."
```
