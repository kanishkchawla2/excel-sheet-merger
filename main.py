import os
import pandas as pd


def get_user_inputs():
    """Get user inputs for the Excel merger"""
    print("=== Excel Sheet Merger Tool ===")
    print("This tool combines specific sheets from multiple Excel files into one master file.\n")

    # Get folder name
    print("STEP 1: Specify Source Folder")
    print("Enter the folder path where your Excel files are stored.")
    print("Examples: 'Leasing Work', 'C:/Documents/Data', '../financial_files'")
    folder_path = input("📁 Folder path: ").strip()

    # Get number of sheets to merge
    print("\nSTEP 2: Number of Sheet Types")
    print("How many different types of sheets do you want to extract from each file?")
    print("Example: If you want Income Statement + Balance Sheet, enter 2")
    while True:
        try:
            num_sheets = int(input("📊 Number of sheet types: "))
            if num_sheets > 0:
                break
            else:
                print("❌ Please enter a number greater than 0.")
        except ValueError:
            print("❌ Please enter a valid number.")

    # Get sheet names to search for
    sheet_names = []
    sheet_prefixes = []

    print(f"\nSTEP 3: Configure Each Sheet Type")
    print("For each sheet type, specify what to look for and how to name it in the output.")
    print("Note: The tool will search for sheets containing your keywords (partial matching).\n")

    for i in range(num_sheets):
        print(f"--- Sheet Type {i + 1} of {num_sheets} ---")

        while True:
            print("What should I search for in the sheet names?")
            print("Examples: 'Income Statement', 'Balance Sheet', 'Cash Flow', 'MCA Income Statement'")
            sheet_name = input(f"🔍 Search term for sheet {i + 1}: ").strip()
            if sheet_name:
                sheet_names.append(sheet_name)
                break
            else:
                print("❌ Search term cannot be empty.")

        # Get prefix for output sheet name
        while True:
            print(f"\nHow should I label '{sheet_name}' sheets in the final file?")
            print("Examples: 'IS' for Income Statement, 'BS' for Balance Sheet, 'CF' for Cash Flow")
            prefix = input(f"🏷️  Short prefix for '{sheet_name}': ").strip()
            if prefix:
                sheet_prefixes.append(prefix)
                break
            else:
                print("❌ Prefix cannot be empty.")
        print()

    # Get output file name
    print("STEP 4: Output File Name")
    print("What should I name the final combined Excel file?")
    print("Examples: 'Combined_Financial_Data.xlsx', 'Master_Report_2024.xlsx'")
    while True:
        output_file = input("💾 Output filename: ").strip()
        if output_file.endswith('.xlsx'):
            break
        elif '.' not in output_file:
            output_file += '.xlsx'
            print(f"✅ Added .xlsx extension: {output_file}")
            break
        else:
            print("❌ Please use .xlsx extension for Excel files.")

    return folder_path, sheet_names, sheet_prefixes, output_file


def merge_excel_files():
    """Main function to merge Excel files based on user inputs"""

    # Get user inputs
    folder_path, target_sheets, sheet_prefixes, output_file = get_user_inputs()

    # Validate folder exists
    if not os.path.exists(folder_path):
        print(f"\n❌ ERROR: Folder '{folder_path}' not found!")
        print("Please check the folder path and try again.")
        return

    # List to store summary data
    summary = []

    # Initialize Excel writer
    try:
        writer = pd.ExcelWriter(output_file, engine='openpyxl')
    except Exception as e:
        print(f"\n❌ ERROR: Cannot create output file '{output_file}': {e}")
        return

    print(f"\n" + "=" * 60)
    print(f"🚀 PROCESSING STARTED")
    print(f"📁 Source folder: {folder_path}")
    print(f"🎯 Looking for: {', '.join(target_sheets)}")
    print(f"💾 Output file: {output_file}")
    print("=" * 60)

    # Loop through Excel files
    excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx')]

    if not excel_files:
        print("\n❌ ERROR: No Excel files (.xlsx) found in the specified folder!")
        print("Please check that:")
        print("  • The folder path is correct")
        print("  • The folder contains .xlsx files")
        print("  • You have permission to access the folder")
        writer.close()
        return

    print(f"\n📋 Found {len(excel_files)} Excel files to process...")

    for file_num, file in enumerate(excel_files, 1):
        file_path = os.path.join(folder_path, file)
        try:
            # Read all sheet names
            sheet_names = pd.ExcelFile(file_path).sheet_names
            base_filename = os.path.splitext(file)[0]

            print(f"\n📄 [{file_num}/{len(excel_files)}] Processing: {file}")
            print(f"   Available sheets: {', '.join(sheet_names)}")

            # Process each target sheet
            for i, (target_sheet, prefix) in enumerate(zip(target_sheets, sheet_prefixes)):
                # Look for the target sheet (partial match)
                found_sheet = next((s for s in sheet_names if target_sheet.lower() in s.lower()), None)

                if found_sheet:
                    # Read the sheet data
                    df = pd.read_excel(file_path, sheet_name=found_sheet)

                    # Create output sheet name: PREFIX_Filename (max 31 chars)
                    output_sheet_name = f"{prefix}_{base_filename}"[:31]
                    df.to_excel(writer, sheet_name=output_sheet_name, index=False)

                    # Add to summary
                    summary.append({
                        "Original File Name": base_filename,
                        "Sheet Type": target_sheet,
                        "Extracted Sheet Name": found_sheet,
                        "Used Sheet Name in Output": output_sheet_name,
                        "Rows": len(df),
                        "Columns": len(df.columns)
                    })

                    print(f"     ✅ Found '{found_sheet}' → Added as '{output_sheet_name}' ({len(df)} rows)")
                else:
                    print(f"     ❌ No sheet found containing '{target_sheet}'")

        except Exception as e:
            print(f"     ⚠️  ERROR processing {file}: {e}")

    print(f"\n" + "=" * 60)
    print("📊 PROCESSING SUMMARY")
    print("=" * 60)

    # Add index sheet
    if summary:
        summary_df = pd.DataFrame(summary)
        summary_df.to_excel(writer, sheet_name="Index", index=False)

        # Print summary statistics
        total_sheets = len(summary)
        total_files = len(set(s['Original File Name'] for s in summary))
        total_rows = sum(s['Rows'] for s in summary)

        print(f"✅ SUCCESS! Processed {total_sheets} sheets from {total_files} files")
        print(f"📈 Total data rows extracted: {total_rows:,}")
        print(f"🗂️  Index sheet created with processing details")

        # Show breakdown by sheet type
        for target_sheet, prefix in zip(target_sheets, sheet_prefixes):
            count = len([s for s in summary if s['Sheet Type'] == target_sheet])
            print(f"   • {target_sheet} ({prefix}_*): {count} sheets")
    else:
        print("❌ FAILED: No sheets were successfully processed!")
        print("Please check that:")
        print("  • Your search terms match actual sheet names")
        print("  • The Excel files contain the sheets you're looking for")
        print("  • The files are not corrupted or password-protected")

    # Save final workbook
    try:
        writer.close()
        if summary:
            print(f"\n💾 Final file saved: {output_file}")
            print("🎉 Process completed successfully!")
        else:
            # Delete empty file if nothing was processed
            if os.path.exists(output_file):
                os.remove(output_file)
    except Exception as e:
        print(f"\n❌ ERROR saving file: {e}")


if __name__ == "__main__":
    merge_excel_files()
