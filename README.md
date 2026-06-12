# Smart Complaint Structuring System

Standalone Streamlit project for turning raw complaint text into structured, dashboard-ready data without modifying the existing dashboard codebase.

## Features

- Single complaint processing from free text plus optional structured fields
- Batch CSV/XLSX upload with auto-detection of complaint text and structured columns
- Hybrid extraction using regex, dictionary matching, and rule-based inference
- Support for fixed-position serialized complaints, random labeled fragments, and natural-language descriptions
- Validation and data quality reporting for missing and unknown fields
- CSV and Excel export for downstream dashboard integration

## Project Structure

- `app.py`: Streamlit entrypoint
- `smart_complaint/extractor.py`: hybrid extraction engine
- `smart_complaint/validators.py`: validation and quality summaries
- `smart_complaint/mappings.py`: keyword and dictionary mappings
- `smart_complaint/utils.py`: normalization, batch helpers, and export utilities
- `smart_complaint/schema.py`: output schema and UI/input metadata

## Run

```bash
cd C:\Users\MSI\Documents\smart-complaint-structuring-system
python -m pip install -r requirements.txt
streamlit run app.py
```

## Access

- The app now opens directly without a login gate.
- Users can access the Streamlit URL and use the complaint tool immediately.
- No approved-user sign-in, password, or access-request flow is required in the live UI.

## Shared-Folder Option

This project is now prepared for a shared-folder rollout:

- Put the app folder in a shared folder your team can access.
- Users can launch the app with:

```text
Launch Smart Complaint.bat
```

If a packaged EXE exists in the folder, the launcher will use it first. Otherwise it will fall back to Python if available on that PC.

## Batch Input Notes

- The app will automatically look for a raw complaint text column such as `Complaint Description`, `Complaint`, `Description`, `Details`, or similar names.
- Structured columns can use the exact dashboard field names or close aliases like `Txn Ref`, `Transaction Amount`, `Phone Number`, or `Receiver Bank`.
- If the uploaded file uses a custom complaint text column name, provide it in the `Optional complaint text column override` input.
- For Excel uploads, the app will automatically use the `Complaints` sheet when that sheet exists.

## Complaint Tracking Format

The app now supports the serialized complaint format used in your `Complaint tracking.xlsx` file. When the `Description` field contains a pipe-delimited complaint record, it is parsed in this order:

```text
Gender|Category|Sub Category|Sender Bank|Receiver Bank|Transaction Amount|Currency|Trxn Ref|Hash Ref|Remark|Biller Name|Card Issue Type|Location|Complaint Level|MB version|Phone OS|Phone Model|MB App version|Account number|Trxn Date|Phone Number|Card Type|ATM location|Root cause
```

When that format is detected, the app parses by fixed position first and only uses regex or inference as fallback for missing values.

## Flexible Description Support

If `Description` does not follow the fixed serialized layout, the app can still extract fields from:

- Natural-language complaints such as `Customer transferred 360 USD from Canadia Bank to ABA Bank on 01-Mar-26. Transaction ref FT2605C00. Priority medium.`
- Random labeled fragments such as `Amount:360|Currency:USD|Sender:Canadia Bank|Receiver:ABA Bank|Date:01-Mar-26`

For those formats, the extractor uses label detection, regex, keyword mapping, and rule-based fallback instead of strict field positions.

## Historical Learning Support

The codebase still includes optional historical-learning utilities, but for safer deployment the Streamlit app does not automatically load any complaint dataset from Desktop or any other local path.

- Direct values found in the complaint input still win first.
- The live app now starts with no hidden historical dataset dependency.
- If you later want dataset-driven fallback classification, it should be added back as an explicit admin-controlled upload or internal configuration step.

## Output Notes

- `Trxn Date` is normalized to `YYYY-MM-DD` where possible.
- `Month` is normalized to `YYYY-MM` when derived from a date.
- Missing or unresolved values are safely filled with `Not Provided` or `Unknown`.

## Integration Readiness

The code is intentionally modular so you can later import the `ComplaintExtractor` and validation helpers into another dashboard or pipeline without rewriting the extraction logic.
