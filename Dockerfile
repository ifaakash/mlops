FROM python:3.12
COPY --from=ghcr.io/astral-sh/uv:latest /uv /uvx /bin/
WORKDIR /app
COPY pyproject.toml uv.lock ./
RUN uv sync --frozen --no-dev --no-install-project
# RUN uv export --format requirements-txt > requirements.txt
# RUN pip install -r requirements.txt
COPY . .
ENV PATH="/app/.venv/bin:$PATH"
CMD ["uvicorn", ""]
CMD ["uvicorn", "src.main:app", "--host", "0.0.0.0", "--port", "8000"]
