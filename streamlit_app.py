from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
import uuid
from pathlib import Path

import streamlit as st

BASE_DIR = Path(__file__).resolve().parent
ALLOWED_EXTENSIONS = {".xlsx", ".xlsm"}

INPUT_FIELDS = [
    ("Lubricant_Product_Liters.xlsx", "Lubricant Product Liters"),
    ("Sale data FY 25-26.xlsx", "Last Year Sales"),
    ("TM Name.xlsx", "TM Name"),
    ("Source_Cost_Center_Data.xlsx", "Source Cost Center Data"),
    ("Outlet_Master.xlsx", "Outlet Master"),
    ("Open_Orders.xlsx", "Open Orders"),
    ("Area Objectives.xlsx", "Area Objectives"),
    ("Sale data FY 26-27.xlsx", "This Year Sales"),
    ("Transit.xlsx", "Transit"),
    ("Outlet Objectives.xlsx", "Monthly Objectives"),
]

st.set_page_config(
    page_title="Sales Dashboard Generator",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    .stApp {
        background: linear-gradient(135deg,#eaf4ff 0%,#f8f2ff 52%,#effcf6 100%);
    }
    .hero {
        padding: 24px 28px;
        border-radius: 18px;
        color: white;
        background: linear-gradient(90deg,#173b70,#3b5fc0,#6b4fc8);
        margin-bottom: 22px;
    }
    .hero h1 { margin: 0; font-size: 30px; }
    .hero p { margin: 6px 0 0; opacity: .9; }
    .info {
        background: white;
        border: 1px solid #dfe8f4;
        border-radius: 16px;
        padding: 16px 20px;
        margin-bottom: 18px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="hero">
      <h1>📊 Sales Dashboard Generator</h1>
      <p>Upload daily SAP sales → merge current-year data → generate both Excel files</p>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="info">
      <b>How it works</b><br>
      Your daily SAP files are merged into the packaged/current-year sales master.
      The app then generates <b>Result.xlsx</b> and
      <b>Sale data FY 26-27 with Today's Input.xlsx</b>.
      Optional master uploads replace the packaged versions for this run only.
    </div>
    """,
    unsafe_allow_html=True,
)

st.header("1. Daily SAP Input")
st.caption("Upload one or more .xlsx/.xlsm daily SAP sales exports.")
daily_files = st.file_uploader(
    "Daily SAP files",
    type=["xlsx", "xlsm"],
    accept_multiple_files=True,
    key="daily_files",
)

st.header("2. Input Workbooks")
st.caption(
    "Leave a file empty to use the version already packaged with the application. "
    "Upload a replacement only when you want to use newer data."
)

uploaded_inputs: dict[str, object] = {}
cols = st.columns(2)
for i, (filename, label) in enumerate(INPUT_FIELDS):
    with cols[i % 2]:
        uploaded_inputs[filename] = st.file_uploader(
            f"{label} — {filename}",
            type=["xlsx", "xlsm"],
            key=f"input_{i}",
        )

st.header("3. Generate")
generate = st.button(
    "⚡ Generate Result.xlsx + This Year Sales with Today's Input",
    type="primary",
    use_container_width=True,
)

def valid_file(name: str) -> bool:
    return Path(name).suffix.lower() in ALLOWED_EXTENSIONS


def _cleanup_job(job_dir: str | None) -> None:
    """Delete a previous generation job after it is no longer needed."""
    if not job_dir:
        return
    try:
        shutil.rmtree(job_dir, ignore_errors=True)
    except OSError:
        pass


def _download_factory(path: str):
    """Return a lazy downloader so the XLSX is not loaded during app reruns."""
    def _open_file():
        return open(path, "rb")
    return _open_file


def _show_downloads() -> None:
    """Show download buttons for the last successful generation."""
    result_path = st.session_state.get("result_path")
    merged_path = st.session_state.get("merged_path")

    if not result_path or not merged_path:
        return

    result = Path(result_path)
    merged = Path(merged_path)

    if not result.is_file() or not merged.is_file():
        st.session_state.pop("result_path", None)
        st.session_state.pop("merged_path", None)
        st.session_state.pop("job_dir", None)
        return

    st.success("Done! Both Excel files have been generated.")

    result_mb = result.stat().st_size / (1024 * 1024)
    merged_mb = merged.stat().st_size / (1024 * 1024)
    st.caption(
        f"Result.xlsx: {result_mb:.1f} MB  •  "
        f"This Year Sales + Today's Input: {merged_mb:.1f} MB"
    )

    if max(result_mb, merged_mb) > 200:
        st.warning(
            "These Excel files are very large. Streamlit keeps download data in memory, "
            "so a large download can exceed the Community Cloud memory limit."
        )

    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            "⬇️ Download Result.xlsx",
            data=_download_factory(str(result)),
            file_name="Result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            on_click="ignore",
            key="download_result",
        )
    with col2:
        st.download_button(
            "⬇️ Download This Year Sales + Today's Input",
            data=_download_factory(str(merged)),
            file_name="Sale data FY 26-27 with Today's Input.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            on_click="ignore",
            key="download_merged",
        )

    log_path = st.session_state.get("log_path")
    if log_path and Path(log_path).is_file():
        with st.expander("Generation log"):
            log_text = Path(log_path).read_text(encoding="utf-8", errors="replace")
            st.text(log_text[-12000:] if log_text else "No console output.")


# Show the previous successful result first. This is deliberately outside the
# Generate button so clicking Download does not rerun the expensive generation.
_show_downloads()

generate = st.button(
    "⚡ Generate Result.xlsx + This Year Sales with Today's Input",
    type="primary",
    use_container_width=True,
)

if generate:
    if not daily_files:
        st.error("Please upload at least one daily SAP Excel file.")
        st.stop()

    bad = [f.name for f in daily_files if not valid_file(f.name)]
    if bad:
        st.error("Only .xlsx or .xlsm files are allowed.")
        st.stop()

    job_root = Path(tempfile.gettempdir()) / "sales_dashboard_streamlit_jobs"
    job_root.mkdir(parents=True, exist_ok=True)

    # Remove the previous successful job only when a new generation starts.
    # We must NOT remove it in finally: the download buttons need the files after
    # the generation script finishes.
    old_job = st.session_state.get("job_dir")
    _cleanup_job(old_job)
    st.session_state.pop("result_path", None)
    st.session_state.pop("merged_path", None)
    st.session_state.pop("log_path", None)

    # Remove abandoned jobs from older sessions, but keep the job currently used
    # by this session.
    current_job = Path(old_job).resolve() if old_job else None
    for old in job_root.iterdir():
        try:
            if old.is_dir() and old.resolve() != current_job:
                shutil.rmtree(old, ignore_errors=True)
        except OSError:
            pass

    job_dir = job_root / uuid.uuid4().hex
    job_dir.mkdir(parents=True, exist_ok=True)
    st.session_state["job_dir"] = str(job_dir)

    stdout_log = job_dir / "generation_stdout.log"
    stderr_log = job_dir / "generation_stderr.log"

    try:
        # Copy only the Python modules required by dashboard.py.
        for filename in (
            "config.py",
            "processor.py",
            "excel_writer.py",
            "incremental_merger.py",
            "dashboard.py",
        ):
            shutil.copy2(BASE_DIR / filename, job_dir / filename)

        shutil.copytree(BASE_DIR / "Input", job_dir / "Input")
        (job_dir / "Daily_Input").mkdir(parents=True, exist_ok=True)
        (job_dir / "Output").mkdir(parents=True, exist_ok=True)
        (job_dir / "Backup").mkdir(parents=True, exist_ok=True)

        # Save daily SAP uploads to disk. Do not keep another in-memory copy.
        for index, upload in enumerate(daily_files, start=1):
            safe_name = Path(upload.name).name
            if not valid_file(safe_name):
                raise ValueError(f"Invalid daily file: {upload.name}")
            target = job_dir / "Daily_Input" / (safe_name or f"daily_{index}.xlsx")
            with target.open("wb") as fh:
                fh.write(upload.getbuffer())

        # Replace packaged inputs only for this generation job.
        for expected_name, upload in uploaded_inputs.items():
            if upload is None:
                continue
            if not valid_file(upload.name):
                raise ValueError(f"{expected_name} must be an .xlsx or .xlsm file.")
            target = job_dir / "Input" / expected_name
            with target.open("wb") as fh:
                fh.write(upload.getbuffer())

        import os

        env = os.environ.copy()
        env["PYTHONUNBUFFERED"] = "1"

        with st.spinner(
            "Generating the dashboard… Large Excel files may take several minutes. "
            "Please keep this page open."
        ):
            # Stream stdout/stderr to disk instead of keeping the complete logs
            # in Streamlit memory. This is safer for long Excel generations.
            with stdout_log.open("w", encoding="utf-8", errors="replace") as out, \
                 stderr_log.open("w", encoding="utf-8", errors="replace") as err:
                completed = subprocess.run(
                    [sys.executable, "dashboard.py"],
                    cwd=job_dir,
                    env=env,
                    stdout=out,
                    stderr=err,
                    text=True,
                    timeout=900,
                )

        result = job_dir / "Output" / "Result.xlsx"
        merged = job_dir / "Output" / "Sale data FY 26-27 with Today's Input.xlsx"

        if completed.returncode != 0 or not result.exists():
            details = (
                stdout_log.read_text(encoding="utf-8", errors="replace")
                + "\n"
                + stderr_log.read_text(encoding="utf-8", errors="replace")
            ).strip()
            raise RuntimeError(details[-12000:] or "Dashboard generation failed.")

        if not merged.exists():
            raise RuntimeError("The merged current-year sales file was not created.")

        # Keep the files on disk for lazy download. Reading both XLSX files with
        # read_bytes() here can consume hundreds of MB and trigger Streamlit's
        # Community Cloud resource limit.
        st.session_state["result_path"] = str(result)
        st.session_state["merged_path"] = str(merged)
        st.session_state["log_path"] = str(stdout_log)

        # Render the download buttons immediately after successful generation.
        _show_downloads()

    except subprocess.TimeoutExpired:
        st.error(
            "Dashboard generation timed out after 15 minutes. "
            "The Excel files may be too large for the available Streamlit server resources."
        )
    except Exception as exc:
        st.error(f"Dashboard generation failed: {exc}")
        details = ""
        if stdout_log.exists():
            details += stdout_log.read_text(encoding="utf-8", errors="replace")
        if stderr_log.exists():
            details += "\n" + stderr_log.read_text(encoding="utf-8", errors="replace")
        if details.strip():
            st.code(details[-12000:], language="text")
