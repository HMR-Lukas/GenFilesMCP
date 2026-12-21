FROM mcr.microsoft.com/dotnet/sdk:10.0 AS schema
WORKDIR /validator
COPY office-validator/OfficeValidator.csproj ./
RUN dotnet restore
COPY office-validator/Program.cs ./
RUN dotnet publish --no-restore -c Release -o /validator/out

# Use Python 3.13 slim image based on Debian Bookworm as the base image
FROM python:3.13-slim-bookworm

# Copy the UV binary from an external container to the /bin directory
COPY --from=ghcr.io/astral-sh/uv:0.10.4 /uv /uvx /bin/

# Provide metric-compatible substitutes for Times New Roman, Arial, Calibri and Cambria.
RUN apt-get update && apt-get install -y \
    libreoffice \
    libreoffice-writer \
    fonts-liberation2 \
    fonts-crosextra-carlito \
    fonts-crosextra-caladea \
    --no-install-recommends \
    && rm -rf /var/lib/apt/lists/*

# Glyph coverage for complex scripts, CJK, symbols and monochrome emoji.
RUN apt-get update && apt-get install -y --no-install-recommends \
    fonts-noto-core fonts-noto-cjk fonts-symbola \
    && fc-cache -f && rm -rf /var/lib/apt/lists/*

# Validate downloaded fonts before exposing them to fontconfig or LibreOffice.
RUN apt-get update && apt-get install -y --no-install-recommends opentype-sanitizer python3-seccomp poppler-utils \
    && rm -rf /var/lib/apt/lists/*

# Set the working directory inside the container
WORKDIR /app

# Copy the project configuration files
COPY pyproject.toml ./
COPY uv.lock ./

# Copy template directorie into the container
COPY src/ ./src/
COPY utils/ ./utils/
COPY tools/ ./tools/

# Install dependencies using UV, leveraging cache for faster builds
RUN --mount=type=cache,target=/root/.cache/uv \
    uv sync --frozen --no-install-project

# Copy the main server script into the container
COPY server.py .

# Synchronize dependencies again to ensure everything is up-to-date
RUN --mount=type=cache,target=/root/.cache/uv \
    uv sync --frozen

# Create an unprivileged user and ensure the application directory is owned by that user.
# Build steps above run as root (needed for package installation). At runtime we drop to
# the unprivileged `app` user to reduce risk from container compromise.
RUN groupadd -r app \
    && useradd -r -g app -d /home/app -m -s /bin/bash app \
    && install -d -o app -g app /home/app/.genfiles \
    && chown -R app:app /app

# Verify native graphics dependencies before replacing the running server.
RUN .venv/bin/python -c "import cv2, cairosvg; assert not cv2.CascadeClassifier(cv2.data.haarcascades + 'haarcascade_frontalface_default.xml').empty()"

# Only the .NET runtime and the local Open XML validator are needed at run time.
COPY --from=schema /usr/share/dotnet/dotnet /opt/dotnet/dotnet
COPY --from=schema /usr/share/dotnet/host /opt/dotnet/host
COPY --from=schema /usr/share/dotnet/shared/Microsoft.NETCore.App /opt/dotnet/shared/Microsoft.NETCore.App
COPY --from=schema /validator/out /opt/office-validator/
RUN /opt/dotnet/dotnet --list-runtimes

# Set HOME and switch to the unprivileged user for runtime
ENV HOME=/home/app
ENV GENFILES_OFFLINE_PDF=1 PYTHONDONTWRITEBYTECODE=1 XDG_CACHE_HOME=/tmp/cache
USER app

# Expose the API port
# EXPOSE 8000

# Set the default command to run the server script (which respects the PORT env var)
CMD ["/app/.venv/bin/python", "server.py"]
