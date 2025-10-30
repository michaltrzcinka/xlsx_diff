# Use Python 3.11 slim image as base
FROM python:3.11-slim

# Set working directory
WORKDIR /app

# Install system dependencies
RUN apt-get update && apt-get install -y --no-install-recommends \
    && rm -rf /var/lib/apt/lists/*

# Copy requirements file
COPY requirements.txt .

# Install Python dependencies
RUN pip install --no-cache-dir -r requirements.txt

# Copy the application scripts
COPY xlsx_diff.py .
COPY xlsx_diff_robust.py .

# Create a directory for input files
RUN mkdir -p /data

# Set the working directory to /data for file operations
WORKDIR /data

# Make the scripts executable
RUN chmod +x /app/xlsx_diff.py /app/xlsx_diff_robust.py

# Set the entrypoint to use the robust version by default
ENTRYPOINT ["python", "/app/xlsx_diff_robust.py"]

# Default command (will show usage if no arguments provided)
CMD []
