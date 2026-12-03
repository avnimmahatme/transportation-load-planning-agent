# ---- Build stage: Chainguard Python -dev image (has pip and a shell) ----
FROM cgr.dev/chainguard/python:latest-dev AS build
USER root
WORKDIR /app
RUN python -m venv /app/venv
ENV PATH="/app/venv/bin:$PATH"
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# ---- Run stage: minimal Chainguard Python image (no shell, runs as nonroot) ----
FROM cgr.dev/chainguard/python:latest
WORKDIR /app
ENV PATH="/app/venv/bin:$PATH" \
    PYTHONUNBUFFERED=1 \
    OUTPUT_ROOT=/tmp/outputs
COPY --from=build /app/venv /app/venv
COPY api.py optimizer.py rough_draft.py final_draft.py uploads.py ./
EXPOSE 8080
# api.py listens on 0.0.0.0 and reads PORT (falls back to 8080)
ENTRYPOINT ["python", "api.py"]
