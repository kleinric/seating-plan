PYTHON := python3
VENV_DIR := .venv
ACTIVATE := $(VENV_DIR)/bin/activate
REQUIREMENTS := requirements.txt

.PHONY: all venv install run clean

all: venv install

venv:
	$(PYTHON) -m venv $(VENV_DIR)

install: $(REQUIREMENTS)
	. $(ACTIVATE) && pip install -r $(REQUIREMENTS)

run:
	mkdir -p out
	. $(ACTIVATE) && python generate_seating_plan.py students.xlsx out/seating_plan

clean:
	rm -rf $(VENV_DIR)