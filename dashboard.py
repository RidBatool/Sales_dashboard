from incremental_merger import merge_daily_sales
from excel_writer import ExcelWriter
from config import OUTPUT_DIR
from shutil import copy2


def main() -> None:
    merge_result = merge_daily_sales()
    print(
        f"{merge_result['message']} Added: {merge_result['added']:,}; "
        f"duplicates skipped: {merge_result['duplicates']:,}."
    )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    merged_sales_output = OUTPUT_DIR / "Sale data FY 26-27 with Today's Input.xlsx"
    if merge_result.get("master"):
        copy2(merge_result["master"], merged_sales_output)
        print(f"Merged current-year sales file created: {merged_sales_output.name}")

    writer = ExcelWriter()
    writer.create_all()
    writer.save()


if __name__ == "__main__":
    main()
