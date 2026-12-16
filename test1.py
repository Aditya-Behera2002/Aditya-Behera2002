from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from pathlib import Path
from io import BytesIO
import pandas as pd
import re


# ============================================================
# APP
# ============================================================

app = FastAPI()


# ============================================================
# PATHS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

INCOMING_DIR = BASE_DIR / "incoming"
PROCESSED_DIR = BASE_DIR / "processed"
TEMPLATE_DIR = BASE_DIR / "template"

TEMPLATE_FILE = TEMPLATE_DIR / "weekly_wages_template.csv"


INCOMING_DIR.mkdir(exist_ok=True)
PROCESSED_DIR.mkdir(exist_ok=True)
TEMPLATE_DIR.mkdir(exist_ok=True)


# ============================================================
# EXPECTED TEMPLATE
# ============================================================

REQUIRED_COLUMNS = [
    "Week",
    "Start Date",
    "End Date",
    "Year",
    "Month",
    "Personnel Number",
    "Employee Name",
    "Personel Area",
    "Poultry/Non-Poultry",
    "Location",
    "Position",
    "Paid Days",
    "Gross",
    "Basic Salary + DA",
    "Total Earnings",
    "Total Deductions",
    "Net Pay",
    "Payment Mode",
    "Bank Name",
    "Account Number"
]


# ============================================================
# EXCEL WEEKNUM
#
# Equivalent to:
#
# =WEEKNUM(Start Date)
#
# Excel default:
# Sunday is first day of week
# ============================================================

def excel_weeknum(dt):

    dt = pd.Timestamp(dt)

    jan_1 = pd.Timestamp(
        year=dt.year,
        month=1,
        day=1
    )

    jan1_sunday_index = (
        jan_1.weekday() + 1
    ) % 7

    week_number = (
        (
            dt.dayofyear
            - 1
            + jan1_sunday_index
        ) // 7
    ) + 1

    return int(week_number)


# ============================================================
# CHECK WHETHER INITIAL FILE ALREADY EXISTS
#
# Initial load is allowed only when there are no previously
# accepted CSVs.
# ============================================================

def initial_load_required():

    incoming_files = list(
        INCOMING_DIR.glob("*.csv")
    )

    processed_files = list(
        PROCESSED_DIR.glob("*.csv")
    )

    return (
        len(incoming_files) == 0
        and len(processed_files) == 0
    )


# ============================================================
# HOME PAGE
# ============================================================

@app.get("/", response_class=HTMLResponse)
def home():

    return """
    <!DOCTYPE html>

    <html>

    <head>

        <title>Weekly Wages Upload</title>

        <style>

            body {
                font-family: Arial, sans-serif;
                background: #f5f6f8;
                margin: 0;
                padding: 0;
            }

            .container {
                width: 650px;
                margin: 70px auto;
                background: white;
                padding: 35px;
                border-radius: 10px;
                box-shadow: 0 2px 10px rgba(0,0,0,0.08);
            }

            h2 {
                margin-top: 0;
            }

            .description {
                color: #555;
                margin-bottom: 30px;
            }

            .section {
                margin-bottom: 30px;
            }

            .download-btn {
                display: inline-block;
                padding: 10px 18px;
                background: #444;
                color: white;
                text-decoration: none;
                border-radius: 5px;
            }

            .upload-box {
                border: 2px dashed #ccc;
                padding: 25px;
                border-radius: 8px;
            }

            input[type="file"] {
                margin-bottom: 20px;
            }

            button {
                padding: 10px 20px;
                border: none;
                background: #222;
                color: white;
                border-radius: 5px;
                cursor: pointer;
            }

            button:hover {
                background: #444;
            }

            #message {
                margin-top: 20px;
                font-weight: bold;
                white-space: pre-line;
            }

            .success {
                color: green;
            }

            .error {
                color: #c62828;
            }

        </style>

    </head>

    <body>

        <div class="container">

            <h2>Weekly Wages Upload</h2>

            <div class="description">
                Download the template, prepare the weekly CSV,
                and upload the completed file.
            </div>


            <div class="section">

                <h3>1. Download Template</h3>

                <a
                    href="/download-template"
                    class="download-btn"
                >
                    Download Template
                </a>

            </div>


            <div class="section">

                <h3>2. Upload Weekly CSV</h3>

                <div class="upload-box">

                    <input
                        type="file"
                        id="csvFile"
                        accept=".csv"
                    >

                    <br>

                    <button onclick="uploadFile()">
                        Upload CSV
                    </button>

                    <div id="message"></div>

                </div>

            </div>

        </div>


        <script>

            async function uploadFile() {

                const fileInput =
                    document.getElementById("csvFile");

                const message =
                    document.getElementById("message");


                message.className = "";


                if (fileInput.files.length === 0) {

                    message.innerText =
                        "Please select a CSV file.";

                    message.className = "error";

                    return;
                }


                const file =
                    fileInput.files[0];


                const formData =
                    new FormData();


                formData.append(
                    "file",
                    file
                );


                message.innerText =
                    "Uploading and validating...";


                try {

                    const response =
                        await fetch(
                            "/upload",
                            {
                                method: "POST",
                                body: formData
                            }
                        );


                    const result =
                        await response.json();


                    if (response.ok) {

                        message.innerText =
                            result.message
                            || "Upload completed successfully.";

                        message.className =
                            "success";

                    }

                    else {

                        message.innerText =
                            result.detail
                            || "Upload failed.";

                        message.className =
                            "error";
                    }

                }

                catch (error) {

                    message.innerText =
                        "Upload failed. Unable to contact server.";

                    message.className =
                        "error";
                }
            }

        </script>

    </body>

    </html>
    """


# ============================================================
# DOWNLOAD TEMPLATE
# ============================================================

@app.get("/download-template")
def download_template():

    if not TEMPLATE_FILE.exists():

        raise HTTPException(
            status_code=404,
            detail="Template file not found."
        )

    return FileResponse(
        path=TEMPLATE_FILE,
        filename="weekly_wages_template.csv",
        media_type="text/csv"
    )


# ============================================================
# UPLOAD
# ============================================================

@app.post("/upload")
async def upload_csv(
    file: UploadFile = File(...)
):

    # ========================================================
    # 1. FILE TYPE
    # ========================================================

    if not file.filename:

        raise HTTPException(
            status_code=400,
            detail="No file selected."
        )

    if not file.filename.lower().endswith(".csv"):

        raise HTTPException(
            status_code=400,
            detail="Only CSV files are allowed."
        )


    # ========================================================
    # 2. READ FILE
    # ========================================================

    content = await file.read()

    if not content:

        raise HTTPException(
            status_code=400,
            detail="Uploaded CSV is empty."
        )


    try:

        df = pd.read_csv(
            BytesIO(content),
            encoding="utf-8-sig"
        )

    except UnicodeDecodeError:

        raise HTTPException(
            status_code=400,
            detail=(
                "Unable to read CSV encoding. "
                "Please save the file as UTF-8 CSV."
            )
        )

    except Exception as e:

        raise HTTPException(
            status_code=400,
            detail=f"Unable to read CSV: {str(e)}"
        )


    if df.empty:

        raise HTTPException(
            status_code=400,
            detail="Uploaded CSV contains no data rows."
        )


    # ========================================================
    # 3. CLEAN COLUMN NAMES
    # ========================================================

    df.columns = (
        df.columns
        .astype(str)
        .str.strip()
    )


    # ========================================================
    # 4. TEMPLATE VALIDATION
    # ========================================================

    missing_columns = [
        column
        for column in REQUIRED_COLUMNS
        if column not in df.columns
    ]


    if missing_columns:

        raise HTTPException(
            status_code=400,
            detail=(
                "Invalid template. Missing columns: "
                + ", ".join(missing_columns)
            )
        )


    # Extra columns can indicate wrong template
    unexpected_columns = [
        column
        for column in df.columns
        if column not in REQUIRED_COLUMNS
    ]


    if unexpected_columns:

        raise HTTPException(
            status_code=400,
            detail=(
                "Invalid template. Unexpected columns found: "
                + ", ".join(unexpected_columns)
            )
        )


    # ========================================================
    # 5. START DATE VALIDATION
    #
    # Required:
    # 01-04-2026
    # 29-07-2026
    # ========================================================

    start_dates = pd.to_datetime(
        df["Start Date"]
        .astype(str)
        .str.strip(),
        format="%d-%m-%Y",
        errors="coerce"
    )


    invalid_start_dates = (
        start_dates.isna()
    )


    if invalid_start_dates.any():

        bad_count = int(
            invalid_start_dates.sum()
        )

        raise HTTPException(
            status_code=400,
            detail=(
                f"{bad_count} invalid Start Date value(s) found. "
                "Required format is DD-MM-YYYY."
            )
        )


    df["_start_date"] = start_dates


    # ========================================================
    # 6. MONTH
    #
    # IMPORTANT:
    #
    # We KEEP Month as TEXT.
    #
    # Source:
    # Apr-26
    # May-26
    # Aug-26
    #
    # It is NOT replaced by Start Date month.
    # ========================================================

    df["Month"] = (
        df["Month"]
        .astype(str)
        .str.strip()
    )


    # Validate format only.
    # Do not modify actual Month column.

    month_validation = pd.to_datetime(
        df["Month"],
        format="%b-%y",
        errors="coerce"
    )


    if month_validation.isna().any():

        invalid_months = (
            df.loc[
                month_validation.isna(),
                "Month"
            ]
            .drop_duplicates()
            .tolist()
        )

        raise HTTPException(
            status_code=400,
            detail=(
                "Invalid Month value(s): "
                + ", ".join(
                    map(str, invalid_months)
                )
                + ". Expected format like Apr-26 or Aug-26."
            )
        )


    df["_month_sort"] = month_validation


    # ========================================================
    # 7. DERIVE WEEKNUM FROM START DATE
    #
    # Ignore uploaded Week column.
    # ========================================================

    df["_week_num"] = (
        df["_start_date"]
        .apply(excel_weeknum)
    )


    df["_week_year"] = (
        df["_start_date"]
        .dt.year
    )


    # ========================================================
    # 8. DETERMINE INITIAL LOAD
    # ========================================================

    is_initial_load = (
        initial_load_required()
    )


    # ========================================================
    # INITIAL LOAD
    #
    # Example file can contain:
    #
    # Apr-26 Week-14
    # Apr-26 Week-15
    # ...
    # Aug-26 Week-31
    #
    # Multiple weeks/months are allowed.
    # ========================================================

    if is_initial_load:

        latest_index = (
            df["_start_date"]
            .idxmax()
        )


        latest_month = (
            df.loc[
                latest_index,
                "Month"
            ]
        )


        latest_week_num = int(
            df.loc[
                latest_index,
                "_week_num"
            ]
        )


        latest_week_label = (
            f"Week-{latest_week_num}"
        )


        stored_filename = (
            f"Initial_to_"
            f"{latest_month}_"
            f"{latest_week_label}.csv"
        )


        target_path = (
            INCOMING_DIR
            / stored_filename
        )


        with open(
            target_path,
            "wb"
        ) as output_file:

            output_file.write(content)


        return {

            "message": (
                "Initial load uploaded successfully.\n\n"
                f"Saved as: {stored_filename}\n"
                f"Rows: {len(df):,}\n"
                f"Latest Month: {latest_month}\n"
                f"Latest Week: {latest_week_label}"
            ),

            "load_type":
                "INITIAL",

            "filename":
                stored_filename,

            "rows":
                len(df),

            "latest_month":
                latest_month,

            "latest_week":
                latest_week_label
        }


    # ========================================================
    # NORMAL WEEKLY LOAD
    #
    # After initial file:
    #
    # Every uploaded CSV must contain only:
    #
    # ONE Month
    # ONE Week
    #
    # Example:
    #
    # Aug-26 + Week-32
    # ========================================================


    # ========================================================
    # 9. ONE MONTH ONLY
    # ========================================================

    unique_months = (
        df["Month"]
        .dropna()
        .unique()
    )


    if len(unique_months) != 1:

        raise HTTPException(
            status_code=400,
            detail=(
                "Upload rejected. "
                "A normal weekly file must contain exactly "
                "one Month. "
                f"Found: {list(unique_months)}"
            )
        )


    # ========================================================
    # 10. ONE WEEK/YEAR ONLY
    # ========================================================

    unique_week_pairs = (
        df[
            [
                "_week_year",
                "_week_num"
            ]
        ]
        .drop_duplicates()
    )


    if len(unique_week_pairs) != 1:

        found = (
            unique_week_pairs
            .astype(str)
            .to_dict("records")
        )

        raise HTTPException(
            status_code=400,
            detail=(
                "Upload rejected. "
                "A normal weekly file must contain exactly "
                f"one week. Found: {found}"
            )
        )


    # ========================================================
    # 11. GET WEEK DETAILS
    # ========================================================

    month_label = str(
        unique_months[0]
    )


    week_year = int(
        unique_week_pairs.iloc[0][
            "_week_year"
        ]
    )


    week_num = int(
        unique_week_pairs.iloc[0][
            "_week_num"
        ]
    )


    week_label = (
        f"Week-{week_num}"
    )


    # ========================================================
    # 12. STORED FILENAME
    #
    # Original filename does not matter.
    #
    # abc.csv
    #
    # becomes:
    #
    # Aug-26_Week-32.csv
    # ========================================================

    stored_filename = (
        f"{month_label}_"
        f"{week_label}.csv"
    )


    target_path = (
        INCOMING_DIR
        / stored_filename
    )


    # ========================================================
    # 13. SAME WEEK UPLOAD
    #
    # Same Month + Week gets same filename.
    #
    # Therefore this replaces the previously uploaded CSV
    # for that exact week.
    #
    # Database replacement logic will be added next.
    # ========================================================

    replacing_existing_file = (
        target_path.exists()
    )


    with open(
        target_path,
        "wb"
    ) as output_file:

        output_file.write(content)


    # ========================================================
    # 14. RESPONSE
    # ========================================================

    if replacing_existing_file:

        message = (
            "Weekly file uploaded successfully.\n\n"
            f"Existing file for {month_label} {week_label} "
            f"was replaced.\n"
            f"Saved as: {stored_filename}\n"
            f"Rows: {len(df):,}"
        )

        load_type = "REPLACEMENT"

    else:

        message = (
            "Weekly file uploaded successfully.\n\n"
            f"Saved as: {stored_filename}\n"
            f"Month: {month_label}\n"
            f"Week: {week_label}\n"
            f"Rows: {len(df):,}"
        )

        load_type = "WEEKLY"


    return {

        "message":
            message,

        "load_type":
            load_type,

        "filename":
            stored_filename,

        "month":
            month_label,

        "week":
            week_label,

        "week_num":
            week_num,

        "week_year":
            week_year,

        "rows":
            len(df)
    }