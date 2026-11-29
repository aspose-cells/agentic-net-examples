// Title: Refresh every PivotTable in an Excel workbook after bulk data updates using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# refresh all pivot tables after modifying worksheet data | Loop through worksheets to refresh PivotTableCollection in .NET | Update pivot cache and recalculate pivots after bulk cell changes using Aspose.Cells | C# foreach example for PivotTable.RefreshData and CalculateData | Programmatically refresh Excel pivot tables after data edit with Aspose.Cells
// Tags: PivotTable.RefreshData and CalculateData in Aspose.Cells | bulk data modification then pivot refresh .NET | iterate worksheets to refresh pivot tables Aspose.Cells | refresh Excel pivot tables programmatically C# | Aspose.Cells pivot cache update after cell changes

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshPivotTablesDemo
{
    // The sample loads an Excel workbook, adds 10 to numeric values in column B rows 2‑10 of the first worksheet, then iterates over every worksheet and each PivotTable, calling RefreshData() and CalculateData() to update the source data cache and recalculate the pivots, and finally saves the workbook to the specified output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths can be supplied as command‑line arguments.
            // If not provided, default file names are used (ensure these files exist in the working directory).
            string inputPath = args.Length > 0 ? args[0] : "InputWorkbook.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "OutputWorkbook.xlsx";

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // Example bulk data change: modify numeric values in column B (index 1)
                // of the first worksheet. Adjust this section to match your actual data changes.
                // -----------------------------------------------------------------
                Worksheet dataSheet = workbook.Worksheets[0];
                Cells cells = dataSheet.Cells;

                // Iterate rows 2‑10 (zero‑based indices 1‑9) and add 10 to each numeric cell.
                for (int row = 1; row <= 9; row++)
                {
                    Cell cell = cells[row, 1]; // Column B
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        double current = cell.DoubleValue;
                        cell.PutValue(current + 10);
                    }
                }

                // -----------------------------------------------------------------
                // Refresh every PivotTable in every worksheet.
                // -----------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    PivotTableCollection pivotTables = ws.PivotTables;
                    if (pivotTables == null || pivotTables.Count == 0)
                        continue;

                    foreach (PivotTable pt in pivotTables)
                    {
                        // Refresh the source data cache and recalculate the pivot.
                        pt.RefreshData();
                        pt.CalculateData();

                        Console.WriteLine($"Refreshed PivotTable '{pt.Name}' on worksheet '{ws.Name}'.");
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
