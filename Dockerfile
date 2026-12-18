# syntax=docker/dockerfile:1
# xlsx2pdf headless container: LibreOffice Calc + CJK fonts + Python package
# Build (core features, MIT/permissive deps only):
#   docker build -t xlsx2pdf .
# Build with optional stamp/page-number/watermark support (adds PyMuPDF, AGPL-3.0):
#   docker build --build-arg INSTALL_STAMP=1 -t xlsx2pdf:full .
# Run:
#   docker run --rm -v "$PWD:/work" xlsx2pdf /work/report.xlsx
FROM debian:bookworm-slim

ARG INSTALL_STAMP=0
ENV DEBIAN_FRONTEND=noninteractive \
    LANG=C.UTF-8 \
    LC_ALL=C.UTF-8 \
    PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1

RUN apt-get update && apt-get install -y --no-install-recommends \
        libreoffice-calc \
        python3 \
        python3-pip \
        python3-setuptools \
        python3-wheel \
        python3-uno \
        fonts-noto-cjk \
        fonts-wqy-microhei \
        fonts-dejavu-core \
        fontconfig \
        ca-certificates \
    && rm -rf /var/lib/apt/lists/* \
    && fc-cache -f

WORKDIR /app
COPY pyproject.toml README_EN.md LICENSE ./
COPY src ./src

RUN if [ "$INSTALL_STAMP" = "1" ]; then \
        pip3 install --no-cache-dir --break-system-packages ".[stamp]"; \
    else \
        pip3 install --no-cache-dir --break-system-packages .; \
    fi \
    && rm -rf /root/.cache

WORKDIR /work
VOLUME ["/work"]
ENTRYPOINT ["xlsx2pdf"]
CMD ["--help"]
