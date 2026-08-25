# PSO Sales Dashboard — Streamlit Deployment

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository, for example `sales_dashboard`.
2. Upload the **contents of this folder** to the repository root.
3. Make sure `streamlit_app.py` is in the repository root.
4. In Streamlit Community Cloud, choose **New app**.
5. Select your GitHub repository, branch `main`, and main file:
   `streamlit_app.py`
6. Deploy.

The repository already contains:
- `requirements.txt` with pinned versions.
- `.python-version` / `runtime.txt` for Python 3.12.14.
- `.streamlit/config.toml` with the Excel upload limit.
- All required Python modules and packaged Input workbooks.

## Important download fix

The Streamlit app generates the Excel files in a temporary server folder and keeps them
on disk until the user downloads them. The download buttons use lazy file opening instead
of `read_bytes()`, and downloading does not trigger a full app rerun.

This is important for large Excel files because Streamlit keeps download data in memory
when it is passed directly as bytes. See the official Streamlit download-button
documentation for the memory behavior.

## If the app shows "Oh no"

Open the Streamlit Cloud app logs. The generation log is also shown in the app after a
successful generation or generation failure. If the Cloud process is killed with no
Python traceback, it is usually a Community Cloud resource/memory issue rather than a
normal Python exception.

The dashboard generation can take several minutes for large sales workbooks. Do not
close the page while it is generating.
