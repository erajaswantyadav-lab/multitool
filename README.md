## Salary Structure Revision Script

This repository includes `salary_structure_revision.py`, a Python script to revise employee salary structures using configurable logic.

### Input CSV columns
- `employee_id`
- `employee_name`
- `ctc` (annual CTC)
- `rating` (e.g., A+, A, B, C, D)
- `variable_pay_pct` (percent of CTC treated as variable)

### Logic implemented
1. Determine hike % from rating map.
2. Apply floor and cap (`floor_hike_pct`, `max_hike_pct`).
3. Compute revised annual CTC.
4. Split fixed CTC (after variable component):
   - Basic = 50% of fixed CTC
   - HRA = `hra_pct` of basic
   - Special allowance = `special_allowance_pct` of basic
   - Other allowance = remainder
5. Estimate monthly payroll:
   - Employee PF = `pf_employee_pct` of basic
   - Employer PF = `pf_employer_pct` of basic
   - Professional tax fixed deduction
   - Estimated net monthly = gross monthly - employee PF - professional tax

### Run
```bash
python3 salary_structure_revision.py \
  --input sample_employees.csv \
  --output revised_salary.csv \
  --config salary_revision_config.json
```

If `--config` is omitted, built-in defaults are used.
