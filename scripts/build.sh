#!/usr/bin/env bash
# 重建全部交付物并跑内容测试与结构校验
set -euo pipefail
cd "$(dirname "$0")/.."
mkdir -p evidence
.venv/bin/python src/build_docs.py | tee evidence/build-log.txt
.venv/bin/python -m pytest | tee evidence/test-output.txt
.venv/bin/python scripts/verify.py | tee evidence/verify-output.txt
