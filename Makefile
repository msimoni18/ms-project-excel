PY := PYTHONPATH=src .venv/bin/python
OUT := dist/ProjectPlanner.xlsx

.PHONY: build lint test golden clean open all

all: lint test build

build:
	$(PY) -m msproject_excel.build -o $(OUT)

lint:
	$(PY) -m msproject_excel.lint

test:
	PYTHONPATH=src .venv/bin/pytest -q

# Re-record the formula snapshot the tests diff against. Run this only after
# reviewing the change -- an unexplained diff here is the bug, not the baseline.
golden:
	$(PY) -m msproject_excel.golden

open: build
	open $(OUT)

clean:
	rm -rf dist .pytest_cache
	find src tests -name '__pycache__' -type d -exec rm -rf {} + 2>/dev/null || true
