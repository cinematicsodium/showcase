# FILTERED APPRAISAL RECORDS

- Combine nine columns from tbl_all_apps.
- Match pay pool, organization, and supervisor.
- Filter by selected plan types.
- Include all nonblank plans when none are selected.
- Sort matching rows by pay pool, division, supervisor, and employee.
- Show a message if no records match.

```vb
=LET(
    pay_pool,           tbl_all_apps[PAY_POOL],
    organization,       tbl_all_apps[ORGANIZATION],
    division,           tbl_all_apps[DIVISION],
    plan_type,          tbl_all_apps[PLAN_TYPE],
    start_date,         tbl_all_apps[PLAN_START_DATE],
    appraisal_status,   tbl_all_apps[APPRAISAL_STATUS],
    employee_name,      tbl_all_apps[EMPLOYEE_NAME],
    supervisor_name,    tbl_all_apps[SUPERVISOR_NAME],

    result_data, HSTACK(
        pay_pool,
        organization,
        division,
        plan_type,
        start_date,
        appraisal_status,
        employee_name,
        supervisor_name,
        IF(SEQUENCE(ROWS(pay_pool)), "")
    ),

    is_match, LAMBDA(
        data_column, selected_value,
        IF(
            selected_value = "",
            data_column <> "",
            data_column = selected_value
        )
    ),

    selected_plans, FILTER($A$4:$A$8, $B$4:$B$8 = TRUE, ""),

    plan_matches, IF(
        COUNTIF($B$4:$B$8, TRUE) = 0,
        plan_type <> "",
        ISINARRAY(plan_type, selected_plans)
    ),

    supervisor_names, UNIQUE(tbl_all_apps[SUPERVISOR_NAME]),

    match_criteria,
        is_match(pay_pool, $B$1)
        * is_match(organization, $B$2)
        * is_match(supervisor_name, supervisor_names)
        * plan_matches,

    IFERROR(
        SORT(FILTER(result_data, match_criteria), {1, 3, 8, 7}),
        "No matching records found."
    )
)
```
