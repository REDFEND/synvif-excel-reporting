# Acceptance before handoff

For each change, derive the expected observable outcome from the request and README. Choose a normal case, a relevant boundary and a failure case for changed behavior. Use disposable synthetic inputs. Never inject faults into a live system. Keep working checks intact.

Run the affected checks during iteration. Before delivery run the acceptance path below for behavior changes. For documentation-only changes verify commands, links and claims. Reuse evidence only if the relevant code, fixtures and environment are unchanged. Repeat fault injection when changing the checks or investigating a missed regression.

Report revision, commands, results, log excerpts or screenshots, and unverified items with reasons. A unit suite alone cannot establish completion. A blocked critical check means partial verification. Keep evidence free of customer data.

## Excel Reporting

Use the README environment. Run `python -B qa_accept.py` and retain the output. Check visible values after creation and refresh, then preservation after the expected missing-source error. Run `python -B test_workflow.py -v` for changes to ETL, workbook, CLI or dependencies. For layout changes inspect the rendered workbook separately.

## Audit evidence · 9eddbe1

The existing suite depends on private _charts and chart1.xml/chart3.xml numbering. Prefer checking plotted series by meaning when revisiting these tests. Repeated CLI launches and workbook generation are the main candidates for profiling. Keep separate file isolation. Use targeted unittest cases during iteration.

    baseline                       Ran 18 tests in 26.210s — OK
    transaction revenue set to 9999 FAILED (failures=2)
    dashboard revenue set to 9999   Ran 18 tests in 26.512s — OK
    new acceptance on same fault   ValueError: NET REVENUE mismatch

Local Linux, pandas 2.2.3 and XlsxWriter 3.3.5. Pinned Windows environment and native Excel display unverified. Actual acceptance log excerpt follows.

    NET REVENUE 410 expected 410
    GROSS PROFIT 210 expected 210
    GROSS MARGIN 0.5121951219512195 expected 0.5121951219512195
    TARGET VARIANCE -150 expected -150
    NET REVENUE 585 expected 585
    GROSS PROFIT 279 expected 279
    GROSS MARGIN 0.4769230769230769 expected 0.47692307692307695
    TARGET VARIANCE -115 expected -115
    PASS visible KPIs and previous file preserved 41dddc93f29c46d6238ccfef4afc93e9b95838185fb318cd7d8c74d397607b17
