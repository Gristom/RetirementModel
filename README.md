# Retirement Home Operating and Financial Simulation Model

## Overview

This project is a Python-based operational and financial simulation model designed to evaluate retirement residence performance across multiple years.

The model transforms a large set of configurable assumptions including occupancy, staffing, care intensity, pricing, benefits, taxes, and lease-up behavior into structured monthly and annual projections.

All calculations are performed programmatically in Python, with results exported to Excel for review and analysis.

---

## Project Goals

- Simulate retirement residence operations over time
- Model lease-up and stabilization behavior
- Evaluate staffing and care cost sensitivity
- Support scenario-based planning through adjustable parameters
- Produce deterministic and reproducible financial outputs

---

## Core Concepts

### Parameter-Driven Modeling

The system is driven entirely by structured input parameters, including:

- suite counts and occupancy assumptions
- permanent and secondary occupancy rates
- per-resident-day (PRD) care intensity values
- wage, benefit, and statutory cost factors
- management fee structures
- annual escalation assumptions

Inputs are defined in structured data objects, allowing scenarios to be evaluated without modifying calculation logic.

---

### Lease-Up and Stabilization Simulation

The model supports:

- gradual lease-up curves
- transition from opening to stabilized occupancy
- continued multi-year modeling after stabilization

This allows the same engine to evaluate both new developments and mature operations.

---

### Deterministic Calculation Engine

All computations are deterministic:

- identical inputs always produce identical outputs
- monthly results roll forward consistently into annual projections

This design supports auditability, repeatability, and scenario comparison.

---

### Excel Output Layer

Results are exported to Excel using openpyxl.

Excel functions solely as an output and review medium.  
All business logic resides in Python rather than spreadsheet formulas.

---

## Model Validation

Before relying on outputs, the simulation was validated against an independently constructed manual reference model.

Validation steps included:

- building a parallel hand-calculated model using identical assumptions
- comparing monthly and annual outputs across multiple scenarios
- reconciling discrepancies to identify logic or assumption errors

This cross-validation process helped ensure computational correctness and increased confidence in the model’s results.

---

## Practical Use

The model was used to support real operational and financial planning scenarios where accuracy and internal consistency were required.

While not intended as a production accounting system, the project emphasizes:

- correctness of calculations
- reproducibility of results
- transparency of modeling logic

when evaluating scenario-based business decisions.

---

## Data Anonymization

All retirement residence names, identifiers, and underlying operational data included in this repository have been fully anonymized.

Both names and data values have been modified or generalized to ensure that:

- no proprietary information is disclosed
- no real residence or organization can be identified

The structural behavior and computational logic of the model are preserved.

---

## Technologies Used

- Python
- openpyxl for Excel output generation
- tkinter for basic input interaction
- pickle for intermediate object serialization

---

## Repository Structure

```
RetirementModel/
├── RetirementHomeModel.py   # Core simulation engine
├── QuickModel.xlsx          # Output template
├── objs.pickle              # Serialized model objects
└── README.md
```

---

## Design Philosophy

- Logic-first modeling: calculations implemented in code, not spreadsheets
- Deterministic execution: reproducible outputs for scenario comparison
- Scenario flexibility: large parameter sets enable rapid experimentation
- Transparency: calculation paths are explicit and traceable
- Separation of concerns: inputs, computation, and output are distinct
