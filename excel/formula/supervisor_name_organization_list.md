# SUPERVISOR NAME ORGANIZATION LIST

- Get unique supervisor IDs and sort them.
- Remove excess blank cells.
- Find each supervisor's name.
- Get the first organization with an Annual plan for each ID.
- Combine each name and organization in parentheses.
- Sort the results.
- Return one column without blanks or errors.

```vb
=LET(
    find_name, LAMBDA(
        supv_id,
        XLOOKUP(
            supv_id,
            tbl_all_apps[SUPERVISOR_ID],
            tbl_all_apps[SUPERVISOR_NAME],
            ""
        )
    ),

    find_org, LAMBDA(
        supv_id,
        INDEX(
            FILTER(
                tbl_all_apps[ORGANIZATION],
                (tbl_all_apps[SUPERVISOR_ID] = supv_id)
                * (ISNUMBER(XMATCH("Annual", tbl_all_apps[PLAN_TYPE])))
            ),
            1
        )
    ),

    id_list,    TRIMRANGE(SORT(UNIQUE(tbl_all_apps[SUPERVISOR_ID]))),
    name_list,  MAP(id_list, find_name),
    org_list,   MAP(id_list, find_org),

    TOCOL(
        SORT(
            MAP(
                name_list,
                org_list,
                LAMBDA(
                    supervisor_name, organization,
                    CONCAT(supervisor_name, " (", organization, ")")
                )
            )
        ),
        3
    )
)
```
