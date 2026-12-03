FROM python:3.11-slim

WORKDIR /app

# Install system deps for pdfplumber / lxml
RUN apt-get update && apt-get install -y --no-install-recommends \
    libxml2 libxslt1.1 libpoppler-cpp-dev \
    && rm -rf /var/lib/apt/lists/*

# Copy MCP server files
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copy the whole WA_gcp_backend so cs_tool is importable via sys.path
# (server.py does: sys.path.insert(0, parent_dir) at runtime)
COPY . /app/rebalance_mcp_support
COPY ../client_monitor /app/client_monitor

WORKDIR /app/rebalance_mcp_support

ENV PORT=8004
EXPOSE 8004

CMD ["python", "server.py"]
