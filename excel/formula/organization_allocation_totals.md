# ORGANIZATION ALLOCATION TOTALS

- Read organization, allocation, and expense data.
- Check A2, A3, and A4 to select which amounts to include.
- Replace excluded amounts with zero.
- Sum the selected amounts for each organization.
- Return each organization with its total.

```vb
=LET(
    org_list,           Allocations!A4#,
    allocation_list,    Allocations!C4#,
    expense1_list,      Allocations!D4#,
    expense2_list,      Allocations!E4#,

    row_count,          ROWS(org_list),
    zero_values,        TOCOL(SEQUENCE(row_count,, 0, 0), 3),

    selected_amounts, HSTACK(
        IF(A2, allocation_list, zero_values),
        IF(A3, expense1_list, zero_values),
        IF(A4, expense2_list, zero_values)
    ),

    result, HSTACK(
        org_list,
        BYROW(selected_amounts, SUM)
    ),

    result
)
```
