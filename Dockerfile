FROM python:3.12-slim
COPY --from=ghcr.io/astral-sh/uv:0.9.18 /uv /uvx /bin/
RUN useradd --create-home --uid 1000 appuser \
    && mkdir -p /app \
    && chown appuser:appuser /app
WORKDIR /app
USER appuser
COPY pyproject.toml uv.lock ./
RUN uv sync --frozen --no-dev --no-install-project
# RUN uv export --format requirements-txt > requirements.txt
# RUN pip install -r requirements.txt
COPY src/ src/
COPY models/ models/
ENV PATH="/app/.venv/bin:$PATH"
CMD ["uvicorn", "src.main:app", "--host", "0.0.0.0", "--port", "8000"]
