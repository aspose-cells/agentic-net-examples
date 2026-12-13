// Title: Refresh every PivotTable in an Excel workbook after bulk data updates using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# refresh all pivot tables after modifying worksheet data | How to programmatically recalculate pivot tables in a .NET Excel file | Iterate through worksheets and refresh pivot tables with Aspose.Cells | Update numeric column values and refresh pivot caches using Aspose.Cells | C# code to refresh pivot tables after bulk data changes in Excel
// Tags: Aspose.Cells refresh pivot tables | C# bulk data update Excel worksheet | PivotTable.RefreshData Aspose.Cells | PivotTable.CalculateData .NET | Iterate worksheets Aspose.Cells | Clear pivot filters Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshAllPivotTables
{
    // The example loads an Excel workbook, increases each numeric value in column B by 10% across all worksheets, then loops through every worksheet's PivotTable collection, calling RefreshData, CalculateData, and clearing filters to fully refresh each pivot table before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Error: Insufficient arguments.");
                Console.WriteLine("Usage: RefreshAllPivotTables.exe <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Example bulk data change: increase every numeric value in column B by 10%
                // Adjust this block to match your actual data modification logic.
                // ------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    Cells cells = ws.Cells;
                    // Determine the used range
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // Iterate through all cells; modify numeric cells in column B (index 1)
                    for (int row = 0; row <= maxRow; row++)
                    {
                        Cell cell = cells[row, 1]; // Column B
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            double original = cell.DoubleValue;
                            double updated = original * 1.10; // increase by 10%
                            cell.PutValue(updated);
                        }
                    }
                }

                // ------------------------------------------------------------
                // Refresh all PivotTables in every worksheet
                // ------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    PivotTableCollection pivots = ws.PivotTables;
                    if (pivots == null || pivots.Count == 0)
                    {
                        // No pivot tables on this sheet; continue to next sheet
                        continue;
                    }

                    foreach (PivotTable pivot in pivots)
                    {
                        // Refresh the source data cache
                        pivot.RefreshData();

                        // Recalculate the pivot table based on the refreshed cache
                        pivot.CalculateData();

                        // Optional: clear any existing filters to ensure full refresh
                        pivot.PivotFilters.Clear();

                        Console.WriteLine($"Refreshed PivotTable \"{pivot.Name}\" on worksheet \"{ws.Name}\".");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
