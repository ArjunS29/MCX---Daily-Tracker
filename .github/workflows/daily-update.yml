# Runs the MCX tracker update automatically on GitHub's computers.
#
# When it runs:
#   - Tuesday to Saturday at 06:37 IST (picks up the previous trading day)
#   - again at 10:07 IST, in case MCX published late (does nothing if already updated)
#   - any time you press "Run workflow" on the Actions tab
#
# Times below are in UTC (IST = UTC + 5:30).

name: Daily MCX tracker update

on:
  schedule:
    - cron: "7 1 * * 2-6"    # 06:37 IST, Tue-Sat
    - cron: "37 4 * * 2-6"   # 10:07 IST, Tue-Sat (backup run)
  workflow_dispatch:
    inputs:
      verify_date:
        description: "Test only: a date already in Raw (YYYY-MM-DD) to compare with MCX. Leave blank for a normal update."
        required: false
        default: ""

permissions:
  contents: write   # lets the workflow save the updated workbook back into this repository

concurrency:
  group: mcx-update
  cancel-in-progress: false

jobs:
  update:
    runs-on: ubuntu-latest
    timeout-minutes: 20
    steps:
      - name: Get the files
        uses: actions/checkout@v5

      - name: Set up Python
        uses: actions/setup-python@v6
        with:
          python-version: "3.12"

      - name: Install libraries
        run: pip install -r requirements.txt

      - name: Test MCX download only (when a verify date was entered)
        if: ${{ github.event.inputs.verify_date != '' }}
        run: python update_mcx_tracker.py --verify "${{ github.event.inputs.verify_date }}"

      - name: Update the workbook
        if: ${{ github.event.inputs.verify_date == '' }}
        run: python update_mcx_tracker.py

      - name: Save the updated workbook to the repository
        if: ${{ github.event.inputs.verify_date == '' }}
        run: |
          if git diff --quiet; then
            echo "No changes to save."
            exit 0
          fi
          git config user.name  "mcx-tracker-bot"
          git config user.email "actions@users.noreply.github.com"
          git add -A
          git commit -m "MCX data update $(TZ=Asia/Kolkata date +'%d-%b-%Y')"
          git push

      - name: Make the workbook downloadable from this run
        if: ${{ github.event.inputs.verify_date == '' }}
        uses: actions/upload-artifact@v6
        with:
          name: MCX-tracker-workbook
          path: "**/*.xlsx"
          retention-days: 7
