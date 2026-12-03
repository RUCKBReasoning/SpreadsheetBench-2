# docker build -f spreadsheet.Dockerfile -t spreadsheetbench-v2 .
#
# One image for both the agent sandbox and the evaluator's LibreOffice recalc.
# LibreOffice comes from The Document Foundation's own .deb release, pinned to an
# exact build and its sha256 (TDF's immutable archive URL), NOT from Debian's apt
# package (Debian ships an older release). Every input of this image is pinned: a
# rebuild gives the same engine, so scores stay comparable. To move to another
# LibreOffice build, change LO_BUILD and both LO_SHA256_* together.
# NOTE: TDF's 26.2.5 aarch64 build segfaults on loading any document (libscfiltlo.so)
# under Docker on Apple Silicon; 26.8.0 works. Test any other pin with the smoke
# test below before trusting it.
FROM python:3.14-trixie@sha256:a11116e648ddd8a05e1120014c8e6ac259f718040b67e2dcd6a7c0b7bab3ff2c

ARG DEBIAN_FRONTEND=noninteractive
ENV TZ=Etc/UTC

WORKDIR /

# Install swe-rex for faster startup
RUN pip install pipx==1.17.12
RUN pipx install swe-rex==1.4.0
RUN pipx ensurepath
ENV PATH="$PATH:/root/.local/bin/"

# Install any extra dependencies
RUN pip install flake8==7.4.1
RUN pip install numpy==2.5.3 pandas==3.0.6 matplotlib==3.11.2 xlsxwriter==3.2.9 tqdm==4.70.1

# Runtime libraries + fonts LibreOffice needs headless.
RUN apt-get update && apt-get install -y --no-install-recommends \
        ca-certificates curl \
        libx11-6 libxinerama1 libxrender1 libxext6 libxrandr2 libxi6 libxcb1 \
        libcairo2 libcups2t64 libdbus-1-3 libglib2.0-0t64 libsm6 libice6 \
        libfreetype6 libfontconfig1 libgl1 libnss3 libnspr4 libxslt1.1 libxml2 \
        fonts-dejavu fonts-liberation \
    && rm -rf /var/lib/apt/lists/*

# LibreOffice: pinned TDF release. The install lands in /opt/libreoffice<major.minor>
# and ships its own Python with the UNO bridge (program/python), which
# open_spreadsheet.py picks up automatically.
ARG LO_VERSION=26.8.1
ARG LO_BUILD=26.8.1.1
ARG LO_SHA256_AMD64=30903df3b9f61360d9660cd707de48cd2831469114492a5008ed58a0ac77d044
ARG LO_SHA256_ARM64=1b069c20dd237f6decad3ea02cb02f39fdf458b03d09c2a9facb7b9b71e6a27a
RUN set -eu; \
    case "$(dpkg --print-architecture)" in \
        amd64) LO_DIR=x86_64;  LO_FILE=x86-64;  LO_SHA="${LO_SHA256_AMD64}" ;; \
        arm64) LO_DIR=aarch64; LO_FILE=aarch64; LO_SHA="${LO_SHA256_ARM64}" ;; \
        *) echo "unsupported architecture"; exit 1 ;; \
    esac; \
    NAME="LibreOffice_${LO_BUILD}_Linux_${LO_FILE}_deb.tar.gz"; \
    curl -fL -o /tmp/lo.tgz "https://downloadarchive.documentfoundation.org/libreoffice/old/${LO_BUILD}/deb/${LO_DIR}/${NAME}"; \
    echo "${LO_SHA}  /tmp/lo.tgz" | sha256sum -c -; \
    mkdir /tmp/lo && tar -xzf /tmp/lo.tgz -C /tmp/lo --strip-components=1; \
    dpkg -i /tmp/lo/DEBS/*.deb; \
    rm -rf /tmp/lo /tmp/lo.tgz; \
    LO_HOME="/opt/libreoffice${LO_VERSION%.*}"; \
    ln -s "$LO_HOME/program/soffice" /usr/local/bin/soffice; \
    ln -s "$LO_HOME/program/soffice" /usr/local/bin/libreoffice; \
    # smoke tests: shared libs resolve, the version is the pinned one, UNO imports,
    # and a real document converts (a broken build can pass --version yet crash on load)
    soffice --headless --version | tee /dev/stderr | grep -q "LibreOffice ${LO_BUILD} "; \
    "$LO_HOME/program/python" -c "import uno; print('pyuno OK')"; \
    printf 'a,b\n1,2\n' > /tmp/t.csv && soffice --headless --norestore --convert-to xlsx --outdir /tmp /tmp/t.csv \
      && test -s /tmp/t.xlsx && rm -f /tmp/t.csv /tmp/t.xlsx && echo "convert OK"

# openpyxl 3.1.x is REQUIRED — older versions (e.g. 3.0.9) silently DESTROY Excel
# data tables (=TABLE()) on save, turning them into hardcoded/blank cells, which
# corrupts any model with sensitivity tables. Install it LAST (so nothing
# downgrades it) and fail the build if the wrong version ends up importable.
RUN pip install --upgrade --force-reinstall openpyxl==3.1.5 et_xmlfile==2.0.0
RUN python3 -c "import openpyxl; assert openpyxl.__version__ == '3.1.5', 'openpyxl is '+openpyxl.__version__"

# The Visualization judge's client (run_visual_vlm_checklist_eval.py).
RUN pip install openai==3.26.0 pillow==12.3.0

# The evaluator is NOT in the image, so the agent's sandbox never holds it: each task ships this repo's
# evaluation/ in tests/eval/ (harbor/make_tasks.py), which Harbor uploads only to the separate verifier sandbox.
# Run from there, recalc.py runs its per-chunk UNO snippet as a local process (SSB_RECALC_IN_IMAGE) instead of a
# nested `docker run`.
ENV SSB_RECALC_IN_IMAGE=1

# The two tools the instance template names, as commands, for agents other than
# SWE-agent (e.g. Harbor's): the same scripts SWE-agent installs.
COPY --chmod=755 SWE-agent/tools/view_xlsx/bin/view_xlsx SWE-agent/tools/submit/bin/submit /usr/local/bin/

# SWE-agent's mount points (run_single.py), where Harbor tasks put the input and expect the output.
RUN mkdir -p /mnt/spreadsheet_data /mnt/spreadsheet_output
# A non-root account that owns the input and output folders, for running the agent unprivileged
# (task.toml [agent] user = "agent"); the tasks built here do not set it yet, so the agent runs as root.
RUN useradd -m -s /bin/bash agent && chown agent:agent /mnt/spreadsheet_data /mnt/spreadsheet_output

SHELL ["/bin/bash", "-c"]
