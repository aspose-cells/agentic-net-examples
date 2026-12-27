using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshPivotTables
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Path to the existing workbook (template) that contains pivot tables
            // 1 - Path to the CSV file with bulk data to import
            // 2 - Path where the refreshed workbook will be saved
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: RefreshPivotTables <WorkbookPath> <CsvDataPath> <OutputPath>");
                return;
            }

            string workbookPath = args[0];
            string csvPath = args[1];
            string outputPath = args[2];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV data file not found at '{csvPath}'.");
                return;
            }

            try
            {
                // Load the workbook that contains the pivot tables
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {workbookPath}");

                // Import CSV data into the first worksheet (you can adjust target sheet/index as needed)
                Worksheet dataSheet = workbook.Worksheets[0];
                Cells cells = dataSheet.Cells;

                string[] csvLines = File.ReadAllLines(csvPath);
                for (int row = 0; row < csvLines.Length; row++)
                {
                    // Simple CSV split – does not handle quoted commas
                    string[] values = csvLines[row].Split(',');

                    for (int col = 0; col < values.Length; col++)
                    {
                        // Trim possible whitespace
                        string cellValue = values[col].Trim();

                        // Try to parse numeric values; otherwise store as string
                        if (double.TryParse(cellValue, out double numeric))
                        {
                            cells[row, col].PutValue(numeric);
                        }
                        else
                        {
                            cells[row, col].PutValue(cellValue);
                        }
                    }
                }
                Console.WriteLine($"Imported {csvLines.Length} rows from CSV into worksheet '{dataSheet.Name}'.");

                // Refresh and recalculate all pivot tables in the workbook
                int refreshedCount = 0;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    foreach (PivotTable pt in ws.PivotTables)
                    {
                        // Refresh the pivot cache from the updated data source
                        pt.RefreshData();

                        // Recalculate the pivot table based on the refreshed cache
                        pt.CalculateData();

                        refreshedCount++;
                        Console.WriteLine($"Refreshed PivotTable '{pt.Name}' on sheet '{ws.Name}'.");
                    }
                }

                Console.WriteLine($"Total pivot tables refreshed: {refreshedCount}");

                // Save the updated workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}