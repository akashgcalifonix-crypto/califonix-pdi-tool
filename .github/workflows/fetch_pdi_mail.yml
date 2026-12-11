name: Fetch Shift-End PDI Email Report

on:
  schedule:
    - cron: "30 13 * * *"   # 7:00 PM IST
    - cron: "30 1 * * *"    # 7:00 AM IST
  workflow_dispatch:

concurrency:
  group: pdi-mail-sync
  cancel-in-progress: false

permissions:
  contents: write

jobs:
  fetch-mail:
    runs-on: ubuntu-latest
    steps:
      - name: Checkout repository
        uses: actions/checkout@v4

      - name: Set up Python
        uses: actions/setup-python@v5
        with:
          python-version: "3.11"

      - name: Install openpyxl
        run: pip install openpyxl

      - name: Fetch & verify shift-end PDI email
        env:
          IMAP_HOST: ${{ secrets.IMAP_HOST }}
          IMAP_USER: ${{ secrets.IMAP_USER }}
          IMAP_PASS: ${{ secrets.IMAP_PASS }}
          MAIL_SENDER_FILTER: ${{ secrets.MAIL_SENDER_FILTER }}
          MAIL_SUBJECT_FILTER: ${{ secrets.MAIL_SUBJECT_FILTER }}
        run: python scripts/fetch_email_pdi.py

      - name: Commit updated PDI feed
        run: |
          git config user.name "PDI Auto-Bot"
          git config user.email "bot@users.noreply.github.com"
          git add data/pdi_feed.json
          if ! git diff --staged --quiet; then
            git commit -m "Auto-sync shift-end PDI report"
            git pull --rebase origin main
            git push
          fi
