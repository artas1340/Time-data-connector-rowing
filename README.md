# Rowing Timing Data

Convert indoor rowing timing exports and official results into a consistent Excel workbook.

## Use the app

1. Upload the ErgoRace `*.json`, `* Results.txt` and `* Splits Data.txt` exports for one competition. Upload one file of each type per heat. Keep a common filename prefix for matching text exports to a heat, such as `DCI - RA`.
2. Add the official results workbook, the Sportis workbook or the ČVS registry CSV if available. The official importer recognizes the category-sheet layout with the `Klub` and `Posádka` header row. The Sportis importer recognizes the headerless `sportis` results sheet.
3. Select **Process files** and choose one category or **All categories**.
4. With split data available, **Include stroke rate after each split (spm)** is selected by default. Each pace is followed by strokes per minute for the same interval. For example, the 200 m pair covers 100–200 m when the splits are 100 m long. Missing rates stay blank. Clear the checkbox for the original pace-only layout.
5. Check the preview and source audit, then select **Download Excel**.

The **Results** sheet follows the DCI reference workbook. It includes club, athlete or crew, birth year, athlete ID, category, placement, finish time, split pace by distance and overall pace per 500 m. The **Sources & Checks** sheet records the input sources, heat placements, differences between split totals and timing finishes, and the results of Sportis and registry comparisons. Split columns are based on the distances present in the input.

## Reconciliation rules

- For category results, the app uses the official workbook first, then Sportis. With ErgoRace alone, it shows heat places. Empty lanes are omitted and DNS rows retain their status.
- Official results are linked to timing by category, name, club and finish time or status. Accent marks are preserved. When the timing source provides no category, a unique match is still required. Conflicts and ambiguous matches appear in the audit.
- When JSON and TXT contain the same heat, JSON supplies the primary timing data and TXT provides a cross-check or fills missing split records. Split-only files require a corresponding Results TXT or JSON.
- Finish time and pace are Excel duration values. A split column represents the interval ending at the stated distance. Overall pace is calculated from finish time and actual race distance when both are available.

Uploads are processed in the active app session. The app does not keep a shared history or write uploaded files to disk. Keep real race exports and registry data outside this repository.

## Run locally

Requires Python 3.12.

```bash
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Run the regression checks with `python -m unittest discover -s tests`.

## Deploy on Streamlit Community Cloud

In [Streamlit Community Cloud](https://share.streamlit.io/), authorize access to the private GitHub repository. Create an app from `artas1340/Time-data-connector-rowing`, branch `main`, entry point `app.py` and Python 3.12. Choose private app visibility and invite the people who should be able to access it. The app uses no external services and needs no Streamlit secrets.

## Repository metadata proposal

| Setting | Proposal | Rationale |
| --- | --- | --- |
| Repository name | `rowing-timing-data` | Starts with the sport and names the data the tool handles. The name still works if new timing providers are added. |
| Description | Convert indoor rowing timing exports and official results into a unified Excel workbook. | States what goes in and what the user gets back. |
| Visibility | Private | Fits a federation pilot with source formats and workflows under development. |
| Default branch | `main` | Gives Streamlit one stable deployment branch. |
| Topics | `rowing`, `ergrace`, `streamlit`, `excel` | Makes the repository easier for collaborators to identify. |
| Website | The verified private Streamlit app URL | Gives collaborators a direct route from the code to the deployed app. |
| Changes after the first release | Use pull requests and require passing checks if the GitHub plan supports it. | Prevents parser regressions from reaching the deployed branch. |
