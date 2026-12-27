# Streaming Top 10 daily tracker

## What is included
- Streaming_Top_10_Tracker.xlsx: Latest Rankings, History, Sources and instructions.
- update_streaming.py: fetches US daily Top 10 movies and shows for nine providers.
- .github/workflows/refresh.yml: scheduled GitHub Actions automation.

## Setup
1. Create a GitHub repository (private is fine) and upload the workbook, update_streaming.py and the .github/workflows/refresh.yml file, preserving its folders.
2. Register at https://streamrank.io/ and confirm your API plan covers all nine providers. StreamRank's published plan descriptions differ; confirm access before paying.
3. In GitHub repository Settings > Secrets and variables > Actions, create repository secret STREAMRANK_API_KEY containing your live key. Never commit it to a file.
4. Under Actions, enable workflows if prompted and run 'Refresh streaming charts' manually once.
5. After a successful run, download/open Streaming_Top_10_Tracker.xlsx from the repository. The workflow commits daily updates automatically.

## Important
- This is a configured starter, NOT an active deployment. GitHub account, API credentials and initial run are required.
- Rank is popularity position within a provider, not measured viewing hours; ranks cannot be compared across providers.
- Script deliberately rejects partial updates, preventing incomplete data from replacing the previous snapshot.
- API response schemas may change. If the first run fails, review the Actions log and adjust parser to the current https://streamrank.io/docs.md schema.
- Scheduled GitHub Actions can be delayed or skipped. 13:17 UTC is 7:17am CST / 8:17am CDT.
- Source attribution: https://streamrank.io/
