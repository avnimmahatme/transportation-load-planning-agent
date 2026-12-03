import os
from typing import Optional

from pydantic import BaseModel

from optimizer import run_optimizer
from rough_draft import run_rough_draft
from final_draft import run_final_lp
from fastapi import FastAPI, UploadFile, File, Form
from uploads import upload_to_bigquery


app = FastAPI(
    title="Event Load Planning API",
    version="1.0"
)


class RoughDraftRequest(BaseModel):
    event: Optional[str] = None
    save_combined_file: bool = True

class OptimizerRequest(BaseModel):
    event: Optional[str] = None
    requested_by: Optional[str] = None
class FinalDraftRequest(BaseModel):
    event: str
    publish: bool = False
    requested_by: Optional[str] = None



@app.get("/health")
def health():
    return {
        "status": "SUCCESS",
        "service": "Event Load Planning API"
    }


@app.post("/rough-draft")
def rough_draft(request: RoughDraftRequest):
    return run_rough_draft(
        event=request.event,
        save_combined_file=request.save_combined_file
    )

@app.post("/optimizer")
async def optimizer(
    event: str = Form(...),
    requested_by: str = Form(...),
    po_data: UploadFile = File(...),
    bid_data: UploadFile = File(...),
    constraints: UploadFile = File(...)
):
    try:
        # Upload PO data
        po_bytes = await po_data.read()

        po_result = upload_to_bigquery(
            file_bytes=po_bytes,
            file_name=po_data.filename,
            data_type="po"
        )

        # Upload Bid data
        bid_bytes = await bid_data.read()

        bid_result = upload_to_bigquery(
            file_bytes=bid_bytes,
            file_name=bid_data.filename,
            data_type="bid"
        )

        # Upload Constraints
        constraints_bytes = await constraints.read()

        constraints_result = upload_to_bigquery(
            file_bytes=constraints_bytes,
            file_name=constraints.filename,
            data_type="constraints"
        )

        # Run Optimizer
        optimizer_result = run_optimizer(
            event=event,
            requested_by=requested_by
        )

        return {
            "status": optimizer_result["status"],
            "event": event,
            "uploads": {
                "po": po_result,
                "bid": bid_result,
                "constraints": constraints_result
            },
            "optimizer": optimizer_result
        }

    except Exception as error:
        return {
            "status": "FAILED",
            "event": event,
            "message": str(error)
        }
@app.post("/final-draft")
async def final_draft(
    event: str = Form(...),
    requested_by: str = Form(...),
    publish: bool = Form(False),
    sid_data: UploadFile = File(...),
    modifications: Optional[UploadFile] = File(None)
):
    try:
        # ---------------------------------------------
        # 1. Upload SID data
        # ---------------------------------------------
        sid_bytes = await sid_data.read()

        sid_result = upload_to_bigquery(
            file_bytes=sid_bytes,
            file_name=sid_data.filename,
            data_type="sid"
        )

        # ---------------------------------------------
        # 2. Upload modifications if provided
        # ---------------------------------------------
        modification_result = None

        if modifications is not None:
            modification_bytes = await modifications.read()

            modification_result = upload_to_bigquery(
                file_bytes=modification_bytes,
                file_name=modifications.filename,
                data_type="modifications"
            )

        # ---------------------------------------------
        # 3. Run Final Draft
        # ---------------------------------------------
        final_result = run_final_lp(
            event=event,
            publish=publish,
            requested_by=requested_by,
            mode="bq"
        )

        return {
            "status": final_result["status"],
            "event": event,
            "uploads": {
                "sid": sid_result,
                "modifications": modification_result
            },
            "final_draft": final_result
        }

    except Exception as error:
        return {
            "status": "FAILED",
            "event": event,
            "message": str(error)
        }
@app.post("/upload")
async def upload_file(
    data_type: str = Form(...),
    file: UploadFile = File(...)
):
    try:
        file_bytes = await file.read()

        result = upload_to_bigquery(
            file_bytes=file_bytes,
            file_name=file.filename,
            data_type=data_type
        )

        return result

    except Exception as error:
        return {
            "status": "FAILED",
            "data_type": data_type,
            "file_name": file.filename,
            "message": str(error)
        }


if __name__ == "__main__":
    import uvicorn

    # Listens on every interface; PORT is set by the hosting platform (8080 locally).
    uvicorn.run(app, host="0.0.0.0", port=int(os.environ.get("PORT", "8080")))
