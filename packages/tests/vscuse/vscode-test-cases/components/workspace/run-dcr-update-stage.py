import base64
import os
import sys


project, payload = sys.argv[1:]
os.environ["PROJECT_DIR"] = project
exec(compile(base64.b64decode(payload, validate=True), "<dcr-update-stage>", "exec"))
