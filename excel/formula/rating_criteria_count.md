# RATING CRITERIA COUNT

- Return 0 when select.many is TRUE.
- Otherwise, filter qry_ratings by rating and 10 criteria.
- Match exact values, exclude listed ratings for "Other", and require nonblank values for empty criteria.
- Count rows that meet all criteria.

```vb
=IF(
    select.many,
    0,
    LET(
        is_match, LAMBDA(
            selected_value, data_range,
            IF(
                selected_value = "Other",
                ISNA(XMATCH(data_range, rating.options)),
                IF(
                    selected_value = "",
                    data_range <> "",
                    data_range = selected_value
                )
            )
        ),

        rating, $D6,

        matches, (
            is_match(rating, qry_ratings[Rating Official Preliminary Rating])
            * is_match(filter.org, qry_ratings[Organization])
            * is_match(filter.paypool, qry_ratings[Pay Pool])
            * is_match(filter.symbol, qry_ratings[Routing Symbol])
            * is_match(filter.rater, qry_ratings[Rating Official Name])
            * is_match(filter.reviewer, qry_ratings[Reviewing Official Name])
            * is_match(filter.appt, qry_ratings[Appointment])
            * is_match(filter.payplan, qry_ratings[Pay Plan])
            * is_match(filter.paygrade, qry_ratings[Pay Grade])
            * is_match(filter.shares, qry_ratings[Shares])
            * is_match(filter.rating, qry_ratings[Rating Official Preliminary Rating])
        ),

        SUM(matches)
    )
)
```
