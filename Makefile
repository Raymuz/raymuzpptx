.PHONY: test run build

test:
	pytest -q

run:
	uvicorn app:app --host 0.0.0.0 --port 7860 --reload

build:
	docker build -t nll-editor .
