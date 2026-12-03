FROM python:3.11-slim

WORKDIR /app

# Install system deps for pdfplumber / lxml
RUN apt-get update && apt-get install -y --no-install-recommends \
    libxml2 libxslt1.1 libpoppler-cpp-dev \
    && rm -rf /var/lib/apt/lists/*

# Copy MCP server files
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . /app/rebalance_mcp_support

WORKDIR /app/rebalance_mcp_support

ENV PORT=8004
EXPOSE 8004

CMD ["python", "server.py"]
