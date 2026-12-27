"""End-to-end automated data preprocessing, Excel workbook, Power BI export, and visual summary CLI."""

from __future__ import annotations

import argparse
from pathlib import Path

from src.excel_reporter import build_excel_executive_report
from src.preprocessing_pipeline import run_preprocessing_pipeline
from src.report_builder import generate_automated_reports
from src.visualizations import generate_all_visualizations


def run_all(raw_csv: Path, project_root: Path) -> dict:
    """Execute preprocessing, Excel automation, chart generation, and executive reporting."""
    results = run_preprocessing_pipeline(raw_csv_path=raw_csv, project_root=project_root)

    excel_path = project_root / "reports" / "Retail_Automation_Executive_Report.xlsx"
    excel_meta = build_excel_executive_report(results, excel_path)

    vis_dir = project_root / "visualizations"
    vis_meta = generate_all_visualizations(
        results,
        out_dir=vis_dir,
        extra_timings={"excel_export": excel_meta["excel_export_sec"]},
    )

    report_meta = generate_automated_reports(
        pipeline_results=results,
        excel_meta=excel_meta,
        vis_meta=vis_meta,
        reports_dir=project_root / "reports",
    )

    audit = results["audit"]
    print("=== AUTOMATED DATA PREPROCESSING AUDIT ===")
    print(f"  Raw Records Ingested         : {audit['raw_rows']:,}")
    print(f"  Exact Duplicates Removed     : {audit['exact_duplicates_removed']:,}")
    print(f"  Missing Desc Recovered (SKU) : {audit['missing_description_recovered_via_sku']:,} / {audit['raw_missing_description']:,}")
    print(f"  Missing CustomerID (Guest)   : {audit['raw_missing_customer_id']:,} (£{audit['guest_revenue_gbp']:,.2f} preserved)")
    print(f"  Quarantined Anomaly Rows     : {audit['quarantined_total_rows']:,}")
    print(f"  Clean Valid Merchandise Rows : {audit['clean_valid_rows']:,} ({audit['clean_retention_pct']:.2f}%)")
    print(f"  Gross Merchandise Revenue    : £{audit['gross_merchandise_revenue_gbp']:,.2f}")
    print(f"  Net Adjusted Revenue (Ex-Wash): £{audit['net_adjusted_revenue_gbp']:,.2f}")
    print(f"  Attribute Completeness       : {audit['raw_completeness_pct']:.2f}% -> {audit['clean_completeness_pct']:.2f}%")

    print("\n=== AUTOMATION EFFICIENCY BENCHMARK ===")
    for stage, sec in audit["timings_sec"].items():
        print(f"  {stage:<28}: {sec:.3f} s")
    print(f"  {'excel_workbook_export':<28}: {excel_meta['excel_export_sec']:.3f} s ({excel_meta['file_size_kb']:.1f} KB)")
    print(f"  {'visual_summaries_8_charts':<28}: {vis_meta['charts_sec']:.3f} s")
    print(f"  {'markdown_and_html_reports':<28}: {report_meta['report_sec']:.3f} s")
    print(f"  {'TOTAL END-TO-END RUNTIME':<28}: {report_meta['total_pipeline_sec']:.2f} s")

    print("\nGenerated Artifacts:")
    print(f"  - Excel Workbook : {excel_meta['excel_path']}")
    print(f"  - Markdown Report: {report_meta['markdown_report']}")
    print(f"  - HTML Report    : {report_meta['html_report']}")
    print(f"  - Visualizations : {len(vis_meta['chart_paths'])} PNG charts in {vis_dir}")
    print(f"  - Power BI Model : {project_root / 'powerbi'}")

    return {
        "results": results,
        "excel_meta": excel_meta,
        "vis_meta": vis_meta,
        "report_meta": report_meta,
    }


def main() -> None:
    project_root = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="Run automated data preprocessing, Excel/BI reporting & visual summaries.")
    parser.add_argument(
        "--input",
        type=Path,
        default=project_root / "dataset" / "online_retail_raw.csv",
        help="Path to raw retail CSV dataset.",
    )
    args = parser.parse_args()
    run_all(raw_csv=args.input, project_root=project_root)


if __name__ == "__main__":
    main()
