# main.py
from fastapi import FastAPI, File, UploadFile, HTTPException, Query
from fastapi.responses import JSONResponse, StreamingResponse
from io import BytesIO, StringIO
import data_utils 
import data_cleaner 
import pandas as pd
from typing import List, Dict, Any, Optional

# --- Configuration: Define Available Manual Operations ---

# This list dictates what a user can select in the /clean-manual endpoint
MANUAL_CLEANING_OPERATIONS = [
    "remove_duplicates",
    "remove_missing_rows",
    "impute_median",
    "impute_mode",
    "one_hot_encode"
]

# --- Initialize the FastAPI application ---
app = FastAPI(
    title="Data Cleaning & EDA API (Non-Visual Output)",
    description="Intelligent pipeline for automated data cleaning, processing, and detailed reporting.",
    version="2.1"
)

# --- Utility Function (remains the same) ---

def get_df_from_store(filename: str) -> pd.DataFrame:
    df = data_utils.global_data_store.get(filename)
    if df is None:
        raise HTTPException(status_code=404, detail=f"Dataset '{filename}' not found. Please upload it first.")
    return df

# --- API Endpoints ---

@app.post("/upload-data", tags=["1. Upload & Inspection"])
async def upload_data_and_inspect(file: UploadFile = File(...)):
    """
    **Step 1: Upload and Inspect.** Uploads file and clearly displays cleaning options.
    """
    file_name = file.filename
    try:
        content = await file.read()
        df = data_utils.load_data(content, file_name)
        inspection_data = data_utils.get_dataset_inspection(df, file_name)
        
        return JSONResponse(content={
            "file_name": file_name,
            "status": "Success - Data Inspected",
            "inspection": inspection_data,
            "cleaning_options": {
                "manual": {
                    "endpoint": f"/clean-manual/{file_name}",
                    "available_operations": MANUAL_CLEANING_OPERATIONS, # <--- DISPLAYED HERE
                    "description": "Select specific actions by sending a list of operations from the available_operations list."
                },
                "automatic": {
                    "endpoint": f"/clean-automatic/{file_name}",
                    "description": "Full intelligent cleaning, preprocessing, and EDA reporting."
                }
            }
        })
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"File upload failed: {str(e)}")


@app.post("/clean-manual/{file_name}", tags=["2. Cleaning Options"])
async def clean_manual(
    file_name: str, 
    # The Query parameter uses the defined list for documentation purposes
    operations: List[str] = Query(..., description=f"List of operations to perform: {MANUAL_CLEANING_OPERATIONS}")
):
    """
    **Manual Cleaning:** Applies user-specified operations.
    """
    df = get_df_from_store(file_name)
    
    try:
        df_cleaned, summary = data_cleaner.apply_manual_cleaning(df, operations)
        cleaned_key = f"{file_name}_MANUAL_CLEANED"
        data_utils.global_data_store[cleaned_key] = df_cleaned
        
        return JSONResponse(content={
            "status": "Manual Cleaning Complete",
            "operations_summary": summary,
            "final_shape": list(df_cleaned.shape),
            "next_step": f"Cleaned data saved as '{cleaned_key}'. Use /download-report/{cleaned_key} to get details."
        })
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Manual cleaning failed: {str(e)}")


# --- Other endpoints (/clean-automatic, /download-report, /download-data) remain the same ---

@app.post("/clean-automatic/{file_name}", tags=["2. Cleaning Options"])
async def clean_automatic(file_name: str):
    """
    **Automated Cleaning:** Executes intelligent cleaning, detailed EDA, and prepares the data for reporting.
    """
    df = get_df_from_store(file_name)
    
    try:
        inspection_data = data_utils.get_dataset_inspection(df, file_name)
        
        # 1. Execute the full pipeline
        df_cleaned, status, report_details = data_cleaner.automated_clean_and_report_logic(
            df, file_name, inspection_data
        )
        
        # 2. Store cleaned data
        cleaned_key = f"{file_name}_AUTO_CLEANED"
        data_utils.global_data_store[cleaned_key] = df_cleaned
        
        # 3. Return summary JSON for immediate user feedback
        return JSONResponse(content={
            "status": status,
            "message": "Automated cleaning and EDA are complete. See summary below.",
            "final_shape": list(df_cleaned.shape),
            "cleaning_summary": report_details.get('cleaning_summary'),
            "key_insights": report_details.get('eda_summary'), 
            "next_step": f"Cleaned data saved as '{cleaned_key}'. Use /download-report/{cleaned_key} to get the full professional DOCX report."
        })
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Automated cleaning failed: {str(e)}")


@app.get("/download-report/{file_name}", tags=["3. Report & Download"])
async def download_report(file_name: str, format: str = Query("docx", description="Format for the report: 'docx' or 'json'")):
    """
    Downloads the detailed cleaning/EDA report in DOCX format.
    """
    # 1. Fetch the data (assumed to be the cleaned DF)
    df = get_df_from_store(file_name) 
    
    try:
        inspection_data = data_utils.get_dataset_inspection(df, file_name)
        
        # 2. Re-run the core logic safely to generate the report details
        df_temp, status, report_details = data_cleaner.automated_clean_and_report_logic(df, file_name, inspection_data)

        # Handle case where the cleaning logic failed (as seen in the previous error)
        if status != "Success":
            # If the logic failed, return a structured error response instead of crashing
            raise HTTPException(
                status_code=500,
                detail=f"Report generation failed due to a processing error in the cleaning logic. Error details: {report_details.get('eda_summary', ['Unknown Error'])[0]}"
            )

        # 3. Handle Download Format
        if format.lower() == 'json':
            return JSONResponse(content={"report_details": report_details})

        if format.lower() == 'docx':
            file_stream = data_cleaner.generate_docx_report(report_details, file_name)
            
            return StreamingResponse(
                file_stream,
                media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                headers={"Content-Disposition": f"attachment; filename={file_name}_CLEANING_REPORT.docx"}
            )
        
        raise HTTPException(status_code=400, detail="Unsupported report format. Choose 'docx' or 'json'.")

    except HTTPException as e:
        # Re-raise explicit HTTP errors
        raise e
    except Exception as e:
        # Catch any other unexpected crash during report assembly
        print(f"CRITICAL ERROR IN DOWNLOAD REPORT: {e}")
        raise HTTPException(status_code=500, detail=f"Internal server error occurred while preparing the report: {str(e)}")
@app.get("/download-data/{file_name}", tags=["3. Report & Download"])
async def download_dataset(file_name: str, format: str = Query("csv", description="Download format: 'csv' or 'excel'")):
    """Downloads the cleaned dataset itself."""
    df = get_df_from_store(file_name)
    
    if format.lower() == 'csv':
        stream = StringIO()
        df.to_csv(stream, index=False)
        response_content = stream.getvalue().encode('utf-8')
        media_type = "text/csv"
        file_ext = "csv"
    elif format.lower() == 'excel':
        stream = BytesIO()
        df.to_excel(stream, index=False, engine='openpyxl')
        response_content = stream.getvalue()
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        file_ext = "xlsx"
    else:
        raise HTTPException(status_code=400, detail="Unsupported download format.")

    return StreamingResponse(
        BytesIO(response_content),
        media_type=media_type,
        headers={"Content-Disposition": f"attachment; filename={file_name.rsplit('.', 1)[0]}_CLEANED.{file_ext}"}
    )