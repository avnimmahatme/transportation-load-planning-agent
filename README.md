# transportation-load-planning-agent
Overview
The Event Load Planning API is a Python FastAPI service supporting the Transportation Operations Event Load Planning proof of concept.

The service provides backend functionality for a Microsoft Copilot Studio agent and supports three Event Load Planning processes:

Optimizer
Rough Draft
Final Draft
Copilot Studio is intended to act as the conversational/orchestration layer. All data validation, BigQuery operations, optimization, and file generation are performed by the Python backend.

Architecture
Copilot Studio | v Event Load Planning API | v Python / OR-Tools CP-SAT | v Google BigQuery

The API is currently tested locally using FastAPI/Uvicorn.

Local development URL:

http://127.0.0.1:8000

Interactive API documentation:

http://127.0.0.1:8000/docs

The production/POC deployment requires an approved HTTPS endpoint.

Runtime
Python: 3.11

Framework:

FastAPI
Uvicorn
Main application:

api.py

Container port:

The application reads the PORT environment variable.

Default container port:

8080

API Endpoints
GET /health
Health check for the service.

Example response:

{ "status": "SUCCESS", "service": "Event Load Planning API" }

POST /optimizer
Runs the Event Load Planner Optimizer.

Inputs:

event
requested_by
PO data file
Bid data file
Constraints file
Processing:

Validates and loads PO data into BigQuery.
Validates and loads Bid data into BigQuery.
Validates and loads Constraints data into BigQuery.
Performs load-plan validation.
Determines transit time and SCAC.
Creates the staging data.
Runs the OR-Tools CP-SAT optimization model.
Calculates ship and delivery dates.
Creates the final optimized load plan.
Writes run history and logging information.
Example output fields:

status
message
run_id
event
load_count
warning_count
solver_status
out_of_sequence_count
POST /rough-draft
Generates supplier-facing Rough Draft Load Plan Excel files.

Input:

event
The endpoint reads the existing optimized load plan from BigQuery.

Outputs include:

status
event
load_count
supplier_count
refer_to_tms_count
file_count
generated file information
Rough Draft does not modify BigQuery data.

POST /final-draft
Creates the Final Load Plan.

Inputs:

event
requested_by
publish
SID file
optional Modifications file
Processing:

Loads Shipment IDs into BigQuery.
Loads modifications into BigQuery when provided.
Reads the existing optimized load plan.
Validates Shipment IDs and modifications.
Applies Shipment IDs.
Applies approved load modifications.
Creates the Final Load Plan.
Generates supplier-facing Final LP Excel files.
Publishing is disabled by default.

When publish=true:

Every load must have a Shipment ID.
The selected event is published to the Final LP repository.
Existing repository rows for that event are replaced.
Google Cloud Project
Project:

analytics-supplychain-trans

Primary dataset:

LAB_TRANS_ANALYTICS

BigQuery Tables
Optimizer inputs
PO_Events_Agent
Bid_Events_Agent
Constraints_event_agent
Optimizer outputs
LP_VALIDATION_ISSUES
LP_STAGING
sep_load_schedule_trans
LP_SWFO_HISTORY
LP_RUN_LOG
Rough Draft input
sep_load_schedule_trans
Final Draft inputs
sep_load_schedule_trans
Sid_Events_Agent
Modifications_event_agent
Final Draft outputs
LP_FINAL_LOAD_PLAN
LP_FINAL_LP_REPOSITORY
LP_RUN_LOG
Additional BigQuery Dependency
The Optimizer can use the following public BigQuery dataset for ZIP-based transit-time fallback:

bigquery-public-data.geo_us_boundaries.zip_codes

This dataset is read only.

Service Identity Requirements
The deployed service should use a dedicated approved runtime service identity.

The runtime identity requires least-privilege access to the BigQuery resources used by the application.

Required capabilities include:

Read:

PO_Events_Agent
Bid_Events_Agent
Constraints_event_agent
sep_load_schedule_trans
Sid_Events_Agent
Modifications_event_agent
bigquery-public-data.geo_us_boundaries.zip_codes
Write:

PO_Events_Agent
Bid_Events_Agent
Constraints_event_agent
Sid_Events_Agent
Modifications_event_agent
LP_VALIDATION_ISSUES
LP_STAGING
sep_load_schedule_trans
LP_SWFO_HISTORY
LP_RUN_LOG
LP_FINAL_LOAD_PLAN
LP_FINAL_LP_REPOSITORY
The application does not require access to EVENTS_SSC in its current design.

No service-account credentials or JSON key files should be stored in the application image.

File Generation
Rough Draft and Final Draft generate Excel files.

Local development output folders:

outputs/rough_draft/

outputs/final_draft/

Generated output files are excluded from the container image through .dockerignore.

For hosted use, generated files will need an approved durable storage location or file-return mechanism accessible to the Copilot Studio user.

Application Files
api.py

FastAPI application and HTTP endpoints
optimizer.py

Event Load Planner and OR-Tools CP-SAT optimization
rough_draft.py

Rough Draft Excel generation
final_draft.py

Final Load Plan, Shipment ID processing, modifications, publishing, and Excel generation
uploads.py

File validation and loading of approved input files into BigQuery
requirements.txt

Python dependencies
Dockerfile

Container definition
.dockerignore

Excludes development/generated content from the image
Deployment
The application has been prepared for containerized deployment.

Dockerfile base image:

python:3.11-slim

Application startup command:

uvicorn api:app --host 0.0.0.0 --port ${PORT}

The preferred deployment target is an approved THD-managed HTTPS hosting platform.

Google Cloud Run is being evaluated as the target platform.

Security Considerations
Do not make BigQuery credentials part of the container image.
Use an approved runtime service identity.
Follow least-privilege IAM principles.
The API should use approved authentication before production use.
Publishing Final LP data is a controlled operation.
The Final Draft backend prevents publishing when Shipment IDs are missing.
Copilot Studio should require explicit user confirmation before calling the Final Draft process with publish=true.
Generated Excel files may contain internal Transportation Operations data and should use approved storage and access controls.
Current POC Status
Locally tested successfully:

Health endpoint
PO upload
Bid upload
Constraints upload
SID upload
Modifications upload
Optimizer
Rough Draft
Final Draft
Rough Draft Excel generation
Final Draft Excel generation
BigQuery reads and writes
Remaining deployment items:

Approved HTTPS hosting.
Runtime service identity and BigQuery permissions.
Copilot Studio environment capacity/Copilot Credits.
Power Platform review of the hosted API endpoint if required.
Hosted file-storage/return approach for generated Excel files.
End-to-end Copilot Studio integration testing.
