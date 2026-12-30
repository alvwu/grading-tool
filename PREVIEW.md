# Teacher workspace (draft)

A separate, optional Streamlit entry point lets us evaluate the workflow without replacing the current application. The existing `app.py`, its calculation functions, and root dependencies are unchanged.

## Try it locally

```sh
python -m pip install -r requirements.txt
streamlit run teacher_preview.py --server.address 127.0.0.1 --browser.gatherUsageStats=false
```

Default mode uses fictional sample records, no uploaded documents. Try Grade transfer and Attendance. Use the four numbered stages: Upload, Configure, Review, Export. Grade transfer supports configurable category keywords, weights (must sum to 100%), max points, optional category averages, and per-item limits. The template JSON contains only category settings; do not put private information in labels or keywords. Preview any worksheet's values and download the exact reviewed Excel file. The workbook retains the existing styling and calculations. The dashboard explicitly separates unweighted totals from final weighted grades, and distinguishes blank, invalid, zero, and excused scores.

## Data handling

- This is a draft for synthetic and de-identified data only. Real student records require a school-approved environment; a public URL is not authorization.
- Run on localhost; no external AI or analytics calls, persistent database, telemetry integration, or server-side saved templates are introduced. Do not deploy publicly from this branch.
- The legacy Numbers parser uses a temporary directory cleaned on completion. The preview adds archive path, size, entry-count, encrypted-entry, and symlink checks before parsing, caps the table, and avoids printing raw parser errors. Uploaded worksheet text is not inserted in HTML. No user/student data is present in the test fixtures.
- Ordinary generated workbooks are passed through byte for byte without a rewrite. Preview exports containing formula/error-like text are neutralized as strings, including in individual student sheets. This is the intentional safety exception, not a grading calculation change.
- Uploaded files remain in the Streamlit session while used. Remove the file and close the session when done. Downloaded files contain the original identifiers, so keep them private.
- Before any deployment for actual student data, review authentication, TLS, server logging, resource isolation, dependencies, retention and school requirements. The current public app remains untouched.

## Tests

```sh
python -m unittest discover -s tests
```

The suite uses synthetic grade and attendance data and checks exact class totals, chronology, missing/excused/zero handling, flexible attendance identifiers, item overrides, template roundtrip/validation, archive checks and formula-like strings. Real Numbers parsing and a current browser walkthrough remain release checks; the environment used for the first draft could not fetch Streamlit from the package registry. Workbook tests executed with a minimal Streamlit import stub; the actual Python conversion and openpyxl serialization were used, not mocked.
