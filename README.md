# 🏆 Hackathon Planner AI

A fullstack web app that scrapes any hackathon website, generates winning project ideas, and produces a complete submission package — all exported to a styled Excel planner.

## Features

- **AI-powered scraping** — paste a URL, Claude extracts deadlines, themes, prizes, judging criteria
- **3 project ideas** — generated and ranked by Claude, with tech stacks and tracks
- **Full submission assets** — GitHub README, demo video script, Devpost description, elevator pitch
- **Submission checklist** — interactive checklist in the browser and in the Excel file
- **Excel export** — 5-sheet styled workbook ready to share with your team

## Quick Start

```bash
git clone https://github.com/cryptochitty/hackathon-planner.git
cd hackathon-planner
pip install -r requirements.txt
export ANTHROPIC_API_KEY=sk-ant-...
python app.py
```

Open http://localhost:5000, enter a hackathon name + URL + your API key, click **Generate Plan**.

## Deploy on Render

1. Fork this repo
2. Create a new **Web Service** on [render.com](https://render.com)
3. Set build command: `pip install -r requirements.txt`
4. Set start command: `gunicorn app:app`
5. Add env var: `ANTHROPIC_API_KEY=sk-ant-...`

## Stack

| Layer | Tech |
|---|---|
| Backend | Python / Flask |
| AI | Claude Sonnet (Anthropic) |
| Scraping | requests |
| Excel | openpyxl |
| Frontend | Vanilla HTML/CSS/JS |
| Deploy | Render / Gunicorn |
