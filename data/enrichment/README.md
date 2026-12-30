# Contact enrichment (optional)

The Vermont open-data record contains **no phone numbers, no email addresses, no
hire dates and no relationship fields**. The only way a contact column can be
filled is from a source outside the dataset.

Put verified contacts here, one row per person, with the name exactly as it appears
in the state data (`Last,First M`):

```
Name,Email,Phone,Source
```

- `Email` and `Phone` should be **work** contacts published by the employer (a
  department page, a board minutes listing, an official directory).
- `Source` is the URL you verified it against.
- Anything left out of this file appears in the workbook as `NA`.

The build merges this file on `Name` and fills the Phone and Email columns in the
Employee Index sheet. It does not guess addresses from name patterns.
