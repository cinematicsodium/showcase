# ANNUAL PLAN STATUS

- Return blank for ignored rows, separated employees, or excluded action codes.
- Calculate the days between the annual plan date and effective date.
- Check the signing limit.
- Report whether a new plan exists or is required.
- Add the annual plan prefix and supervisor status.

```vb
=IF(
    OR(
        [@ShouldIgnore],
        N([@SeparationDate]) > 0,
        NOT(ISINARRAY([@NOACode], noa.new_plan[codes]))
    ),
    "",
    LET(
        status_prefix, "ANNUAL_PLAN: ",
        days_active,   ABSDIFFERENCE([@AnnualPlanDate], [@EffDt]),

        plan_status, IF(
            days_active <= plan.max_days_to_sign,
            "new plan exists. StartDate=" & ISODATE([@AnnualPlanDate]),
            "New plan required."
        ),

        status_prefix & [@SupvStatus] & plan_status
    )
)
```
