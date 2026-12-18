# Methodology

1. Read Oracle and Rubik daily count extracts by OpCo.
2. Standardize column names and OpCo codes; normalize table names by removing spaces and underscores.
3. Left join Rubik counts to Oracle counts on OpCo and normalized table name.
4. Calculate signed count difference and classify by absolute threshold 5,000.
5. Aggregate validation classifications into separate Excel tabs.
6. Run sequentially via batch file and schedule with Windows Task Scheduler.

**Review before production:** duplicate keys, missing sheets, Rubik-only records, data freshness, and error propagation.
