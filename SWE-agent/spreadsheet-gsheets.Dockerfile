# Google Sheets runs: the lines added to spreadsheet.Dockerfile. Not built on its own: harbor/ssb_gsheets.py builds
# spreadsheet.Dockerfile + this file as one E2B template (E2B cannot pull a local base image). A local image:
#   cat SWE-agent/spreadsheet.Dockerfile SWE-agent/spreadsheet-gsheets.Dockerfile \
#     | docker build -f - -t spreadsheetbench-v2-gsheets:pinned .
#
# Adds the Sheets API client, the grader the verifier runs (python3 -m gsheets grade) and the agent's `gsheet`
# command. .dockerignore keeps out .secrets/ (logins), gsheets/manifest/ (local manifests name the golden Sheets),
# gsheets/pipeline/fixes/ (the fix rows and accepted differences describe the workbooks) and any private_scripts/.
# E2B templates do not carry ENV into commands, so the commands set PYTHONPATH themselves.

RUN pip install google-api-python-client==2.201.0 google-auth==2.62.1 google-auth-httplib2==0.4.4 httplib2==0.32.1

COPY gsheets/ /opt/ssb/gsheets/
RUN rm -rf /opt/ssb/gsheets/manifest /opt/ssb/gsheets/pipeline/fixes /opt/ssb/gsheets/tests \
    && printf '#!/bin/sh\nPYTHONPATH=/opt/ssb exec python3 -m gsheets.agent_cli "$@"\n' > /usr/local/bin/gsheet \
    && chmod 755 /usr/local/bin/gsheet \
    && PYTHONPATH=/opt/ssb python3 -c "import gsheets.grader.grade, gsheets.agent_cli; print('gsheets OK')"
ENV PYTHONPATH=/opt/ssb
