"""本機試行雲端版（開發／e2e 用）：python -m documd_cloud.dev [--port 18100]"""

import argparse

from werkzeug.serving import run_simple

from documd_cloud.app import app

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=18100)
    a = ap.parse_args()
    print(f"雲端版本機試行：http://localhost:{a.port}", flush=True)
    run_simple("127.0.0.1", a.port, app, threaded=True)
