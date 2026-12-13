// Title: How to validate a PivotTable has at least one data field before calling CalculateData using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# check if PivotTable DataFields collection is empty before CalculateData | C# code to ensure a PivotTable contains data fields prior to refreshing in Aspose.Cells | Validate PivotTable data fields in .NET to prevent calculation errors with Aspose.Cells | How to programmatically verify PivotTable data fields exist in an Excel workbook using Aspose.Cells | Avoid PivotTable calculation exception by checking DataFields count in Aspose.Cells C#
// Tags: Aspose.Cells PivotTable data field validation | C# PivotTable DataFields count check | Aspose.Cells conditional CalculateData execution | Excel PivotTable validation with Aspose.Cells .NET | prevent PivotTable calculation error Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableValidationDemo
{
    // The example loads an Excel workbook (creating a sample file with a PivotTable if needed), retrieves the first PivotTable, and verifies that its DataFields collection is not null and contains at least one field. Only when the validation succeeds does it refresh the source data, run CalculateData, and save the workbook; otherwise it logs a validation failure to avoid runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file that contains the PivotTable.
            // Change this path to point to your actual file.
            string inputFile = "PivotData.xlsx";
            string outputFile = "PivotData_Processed.xlsx";

            try
            {
                // Load the workbook. If the file does not exist, create a sample workbook with a PivotTable.
                Workbook workbook;
                if (!System.IO.File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbookWithPivot();
                    workbook.Save(inputFile);
                    Console.WriteLine($"Sample workbook saved as \"{inputFile}\".");
                }
                else
                {
                    workbook = new Workbook(inputFile);
                }

                // Assume the PivotTable is on the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                PivotTableCollection pivots = sheet.PivotTables;

                if (pivots.Count == 0)
                {
                    Console.WriteLine("No PivotTable found in the worksheet.");
                    return;
                }

                // For demonstration, we work with the first PivotTable.
                PivotTable pivot = pivots[0];
                Console.WriteLine($"Processing PivotTable \"{pivot.Name}\".");

                // Validate that the PivotTable has at least one data field.
                if (pivot.DataFields == null || pivot.DataFields.Count == 0)
                {
                    Console.WriteLine("Validation failed: The PivotTable does not contain any data fields.");
                    // Optionally, you could add a data field here or abort further processing.
                }
                else
                {
                    Console.WriteLine($"PivotTable contains {pivot.DataFields.Count} data field(s). Proceeding with calculations.");

                    // Refresh the source data and recalculate the PivotTable.
                    pivot.RefreshData();
                    pivot.CalculateData();

                    // Save the workbook after successful calculation.
                    workbook.Save(outputFile);
                    Console.WriteLine($"PivotTable calculations completed. Workbook saved as \"{outputFile}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance containing sample data and a PivotTable.</returns>
        private static Workbook CreateSampleWorkbookWithPivot()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate sample data (A1:C9)
            string[] fruits = { "grape", "blueberry", "kiwi", "cherry", "grape", "blueberry", "kiwi", "cherry" };
            int[] years = { 2020, 2020, 2020, 2020, 2021, 2021, 2021, 2021 };
            int[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120 };

            cells["A1"].Value = "fruit";
            cells["B1"].Value = "year";
            cells["C1"].Value = "amount";

            for (int i = 0; i < fruits.Length; i++)
            {
                cells[i + 1, 0].Value = fruits[i];
                cells[i + 1, 1].Value = years[i];
                cells[i + 1, 2].Value = amounts[i];
            }

            // Add a PivotTable based on the data range.
            PivotTableCollection pivots = ws.PivotTables;
            int pivotIndex = pivots.Add("=Sheet1!A1:C9", "E5", "SamplePivot");
            PivotTable pivot = pivots[pivotIndex];

            // Add fields to the PivotTable.
            pivot.AddFieldToArea(PivotFieldType.Row, "fruit");
            pivot.AddFieldToArea(PivotFieldType.Column, "year");
            pivot.AddFieldToArea(PivotFieldType.Data, "amount");

            // Apply a simple style.
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

            // Refresh and calculate so the PivotTable is ready.
            pivot.RefreshData();
            pivot.CalculateData();

            return wb;
        }
    }
}
