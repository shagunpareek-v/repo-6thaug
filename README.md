# Quality Tools

Internal tooling for QA review workflows.

## [`parse-submissions/`](parse-submissions)

CLI that parses the Practice Case Submissions Google Forms xlsx export into
normalized JSON or per-sheet CSV.

```
cd parse-submissions
pip install -r requirements.txt
python parse_submissions.py path/to/export.xlsx
```

## [`quality-score-card/`](quality-score-card)

Boldr's Quality Score Card — a browser-based (Vite + React) tool that turns a
QA review spreadsheet into a per-agent and per-team pass/fail score card.
Runs entirely client-side.

```
cd quality-score-card
npm install
npm run dev
```
