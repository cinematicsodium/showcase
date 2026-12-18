# NOTICE TEMPLATE MERGE

- Return the validation message if the notice is invalid.
- Format dates and build a field-value mapping.
- Check for errors in the specified range.
- Return the first error if one exists.
- Otherwise, replace each placeholder in the notice template with its mapped value.

```vb
=IF(
    NOT(notice.is_valid),
    notice.validation,

    LET(
        format_date, LAMBDA(d, TEXT(d, "mmm. dd, yyyy")),

        field_mapping, VSTACK(
            HSTACK("fy.current_fy",             fy.current_fy),
            HSTACK("fy.end_date",               format_date(fy.end_date)),

            HSTACK("employee.first_name",       notice.employee.first_name),
            HSTACK("employee.last_name",        notice.employee.last_name),

            HSTACK("supv.first_name",           notice.supv.first_name),
            HSTACK("supv.last_name",            notice.supv.last_name),

            HSTACK("hrc_email",                 notice.hrc_email),
            HSTACK("hrl_email",                 notice.hrl_email),

            HSTACK("action.code",               notice.action.code),
            HSTACK("action.description",        notice.action.description),
            HSTACK("action.effective_dt",       format_date(notice.action.effective_dt)),

            HSTACK("plan.fy",                   notice.plan.fy),
            HSTACK("plan.start_dt",             format_date(notice.plan.start_dt)),
            HSTACK("plan.midpoint_dt",          format_date(notice.plan.midpoint_dt)),
            HSTACK("plan.end_dt",               format_date(notice.plan.end_dt)),
            HSTACK("plan.deadline_dt",          format_date(notice.plan.deadline_dt)),
            HSTACK("plan.type",                 notice.plan.type),
            HSTACK("plan.org",                  notice.plan.org),

            HSTACK("previous.plan.org",         previous.plan.org),
            HSTACK("previous.plan.start_dt",    format_date(previous.plan.start_dt)),
            HSTACK("previous.plan.end_dt",      format_date(previous.plan.end_dt)),
            HSTACK("previous.supv.first_name",  PROPER(previous.supv.first_name)),
            HSTACK("previous.supv.last_name",   PROPER(previous.supv.last_name))
        ),

        validation_errors, FILTER($A$32:$B$41, LEFT($B$32:$B$41, 1) = "_", ""),

        IF(
            SUM(--(validation_errors <> "")) > 0,
            TEXTJOIN(" ", TRUE, CHOOSEROWS(validation_errors, 1)),
            REDUCE(
                template.body,
                SEQUENCE(ROWS(field_mapping)),
                LAMBDA(
                    current_text, item_index,
                    SUBSTITUTE(
                        current_text,
                        "$" & INDEX(field_mapping, item_index, 1),
                        TRIM(INDEX(field_mapping, item_index, 2))
                    )
                )
            )
        )
    )
)
```
