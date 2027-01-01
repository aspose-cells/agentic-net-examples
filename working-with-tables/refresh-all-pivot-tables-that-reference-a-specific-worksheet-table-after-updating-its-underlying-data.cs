using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Tables;

namespace RefreshPivotTablesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the source and destination workbooks
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";
            // Name of the worksheet table (ListObject) whose data has changed
            const string tableName = "MyTable";

            try
            {
                // Ensure the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // 1. Locate and update the specified worksheet table
                // ------------------------------------------------------------
                ListObject? targetTable = null;
                Worksheet? targetSheet = null;

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (ListObject lo in sheet.ListObjects)
                    {
                        // Use DisplayName for compatibility with older Aspose.Cells versions
                        if (lo.DisplayName.Equals(tableName, StringComparison.OrdinalIgnoreCase))
                        {
                            targetTable = lo;
                            targetSheet = sheet;
                            break;
                        }
                    }

                    if (targetTable != null)
                        break;
                }

                if (targetTable == null)
                {
                    Console.WriteLine($"Table \"{tableName}\" was not found in the workbook.");
                    return;
                }

                // Example update: increment the first data cell of the table
                Cell firstDataCell = targetTable.DataRange[0, 0];
                double originalValue = firstDataCell.DoubleValue;
                double newValue = originalValue + 10;
                firstDataCell.PutValue(newValue);
                Console.WriteLine($"Updated table \"{tableName}\" first data cell from {originalValue} to {newValue}.");

                // ------------------------------------------------------------
                // 2. Refresh all pivot tables that depend on the updated table
                // ------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PivotTableCollection pivots = sheet.PivotTables;
                    for (int i = 0; i < pivots.Count; i++)
                    {
                        PivotTable pivot = pivots[i];
                        try
                        {
                            // Refresh the pivot cache (new source data)
                            pivot.PivotCache?.Refresh();

                            // Recalculate the pivot table data
                            pivot.CalculateData();

                            Console.WriteLine($"Refreshed PivotTable \"{pivot.Name}\" on sheet \"{sheet.Name}\".");
                        }
                        catch (Exception exPivot)
                        {
                            Console.WriteLine($"Failed to refresh PivotTable \"{pivot.Name}\": {exPivot.Message}");
                        }
                    }
                }

                // ------------------------------------------------------------
                // 3. Save the workbook with refreshed pivot tables
                // ------------------------------------------------------------
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                catch (Exception exSave)
                {
                    Console.WriteLine($"Failed to save workbook: {exSave.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}