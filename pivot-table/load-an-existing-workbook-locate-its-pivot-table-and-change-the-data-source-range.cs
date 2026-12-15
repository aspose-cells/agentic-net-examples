// Title: C# example: Change an existing pivot table’s data source range and sheet using Aspose.Cells
// Common Searches: Aspose.Cells C# change pivot table source range programmatically | how to update pivot table data source sheet and range with Aspose.Cells .NET | example code to refresh a pivot table after changing its data source in Aspose.Cells | load workbook and modify first pivot table source range using Aspose.Cells C# | change pivot table source range without recreating the pivot in Aspose.Cells
// Tags: Aspose.Cells PivotTable.ChangeDataSource method | Aspose.Cells RefreshData for pivot tables | Aspose.Cells locate pivot tables in workbook | Aspose.Cells set new data source array | Aspose.Cells save modified workbook

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableDataSourceChanger
{
    // The sample loads a workbook, finds the first worksheet that contains a pivot table, updates that pivot table’s data source to a new range and sheet name supplied via command‑line arguments, refreshes and recalculates the pivot, and saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // args[0] - path to the existing workbook (required)
            // args[1] - path for the output workbook (optional, default: "ModifiedWorkbook.xlsx")
            // args[2] - new data source range (optional, default: "C1:D4")
            // args[3] - sheet name of the new data source (optional, default: "Sheet1")
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: PivotTableDataSourceChanger <inputWorkbookPath> [outputWorkbookPath] [newDataRange] [newSheetName]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "ModifiedWorkbook.xlsx";
            string newRange = args.Length > 2 ? args[2] : "C1:D4";
            string newSheetName = args.Length > 3 ? args[3] : "Sheet1";

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded from \"{inputPath}\".");

                // Locate the first pivot table in the workbook
                PivotTable targetPivot = null;
                Worksheet targetWorksheet = null;

                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.PivotTables.Count > 0)
                    {
                        targetPivot = ws.PivotTables[0];
                        targetWorksheet = ws;
                        break;
                    }
                }

                if (targetPivot == null)
                {
                    Console.WriteLine("No pivot tables were found in the workbook.");
                    return;
                }

                Console.WriteLine($"Found pivot table \"{targetPivot.Name}\" on worksheet \"{targetWorksheet.Name}\".");

                // Prepare the new data source array.
                // The first element is the range, the second element is the sheet name.
                string[] newDataSource = new string[] { newRange, newSheetName };

                // Change the data source of the pivot table
                targetPivot.ChangeDataSource(newDataSource);
                Console.WriteLine($"Pivot table data source changed to range \"{newRange}\" on sheet \"{newSheetName}\".");

                // Refresh and recalculate the pivot table to apply the new source
                targetPivot.RefreshData();
                targetPivot.CalculateData();
                Console.WriteLine("Pivot table refreshed and data calculated.");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
