# Refreshing dashboard data

The dashboard loads `dashboard-data.json` beside `index.html`; end users do not
upload files. Each month, regenerate the JSON from the updated workbook and
publish both files together:

```powershell
python -m pip install -r requirements.txt
python build_dashboard_data.py "C:\path\to\updated-workbook.xlsx"
```

When SEBN data is maintained in a separate workbook, pass it with
`--sebn-file` so its rows replace the SEBN data in the main workbook:

```powershell
python build_dashboard_data.py "C:\path\to\updated-workbook.xlsx" `
  --sebn-file "C:\path\to\SEBN-workbook.xlsx"
```

The supplemental workbook must contain SEBN rows only. Its metric,
eStore, engagement, marketable, and audience data are imported both as
region totals and as language-level rows. The Language filter defaults to
`All Languages`, which uses the region totals to avoid double counting. Its
values come from the supplemental workbook's Segment column. Campaigns can be
filtered by language; forms are not language-filterable because the
supplemental form sheet does not contain a Segment column.
The Forms detail table displays all source fields: Year, Quarter, Month,
Region, Form Name, Type, Country, Total submission, Unique Submission,
New Contacts, and Marketable Contacts.
If a row has `SEBN` in Segment and a language value in Region, the converter
recognizes and normalizes those reversed values; other non-SEBN region values
remain errors.
Language choices are shown only when Region is SEBN; for All Regions or any
other region, the filter offers only `All Languages`.
For campaign records, the source region `SEUK` is mapped to the dashboard's
`SEUK SMB` region filter. If a campaign/email pair appears under both source
region labels, the existing `SEUK SMB` row is retained to avoid counting the
same send twice. Campaign detail includes the source Sent On date in ISO
`YYYY-MM-DD` format so separate sends can be distinguished. Missing or
unavailable Sent On values display as `Not available`; malformed dates are
reported as converter errors.

The converter checks relevant workbook sheets and ignores `NA`, `N/A`, and
`Blank` values rather than treating them as zero. The `Active contacts` sheet
is out of scope and excluded from the dashboard audit. Country rows are grouped
by region; when a region has an `All` summary row, the summary is used instead
of adding the country rows a second time. Country rows are also retained for
the Country filter. The template sheets `Sheet1`, `Sheet2`, and `Sheet3` are
classified as placeholders and excluded. The converter normalizes the known
`Beligum` spelling to `Belgium`.
It imports populated database, consent, New Subscribers, New UnSubscribers,
marketable, campaign, form, eStore, Engaged Contacts, Touched Contacts, and
audience data. The dashboard status tooltip identifies sheets
with repeated placeholder values
and sheets with no numeric data. Product columns include `Blank` when the
workbook provides it. Campaign detail includes total and unique clicks when
provided by the source sheet. CTR is calculated as total clicks divided by
delivered; summary and monthly rates use the ratio of summed clicks to summed
deliveries. Open counts remain unavailable when the source sheet omits its
unique-open column. Review converter warnings for rows with
missing keys and the dashboard data-status note after each refresh.

The dashboard's Country filter uses country-specific rows where available and
preserves region totals for the `All Countries` selection. It applies to
country-bearing metrics, campaign and form details, eStore, engagement, and
audience dimensions. For Netherlands, SEBN language rows are included in the
country scope: `All Languages` uses the SEBN aggregate to avoid double
counting, while a specific language selects its matching segment. Campaign and
form rows continue to use their explicit Country values.
When the Quarter / Half Yearly filter is `All Periods` or the Month filter is
`All Months`, the dashboard shows the latest available year and month for the
current filters rather than adding monthly snapshots across years. All-region
totals still combine regions for that one selected year-month.

Supplying `--sebn-file` replaces the main workbook's SEBN records throughout
the dashboard; other regions remain sourced from the main workbook.

For non-SEBN Region selections, January through September in FY25 and FY26
(Jan'25–Sep'26) are hidden across the dashboard, including Campaigns. When
Region is SEBN, all available months are shown. This is display-only; the source
JSON is unchanged. Month and Quarter/Half Year selections also limit monthly
trend charts to the selected period.
On the Campaigns tab, the Campaign CTR Year-over-Year chart compares
delivered-based CTR by fiscal year; select `All Years` to see separate FY25
and FY26 lines. Region and language filters apply to this comparison. The SEBN
source has no unique-open counts, so the existing campaign performance trend
does not show an Open Rate line for SEBN.
The Audience Dimensions tab shows the SEBN marketable-audience comparison by
language segment only when Region is set to SEBN. It includes all available
segments regardless of the selected Language filter; other filters still apply
where the source provides matching data.

Serve the dashboard from a web server; opening `index.html` directly from disk
does not allow the browser to fetch its adjacent JSON file. Keep the hosting
location access-controlled when the workbook contains sensitive data. The
dashboard revalidates the JSON on each visit so monthly updates stay current
without forcing browsers to discard their cached copy. For faster repeat loads,
enable ETag or Last-Modified validation and gzip/Brotli compression on the host.
