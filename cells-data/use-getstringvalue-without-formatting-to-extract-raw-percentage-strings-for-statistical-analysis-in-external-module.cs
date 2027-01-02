using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotPercentageExtractor
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage: PivotPercentageExtractor.exe [inputExcelPath] [outputTextPath]
        /// If arguments are omitted, defaults are "input.xlsx" and "pivot_percentages.txt".
        /// </summary>
        static void Main(string[] args)
        {
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "pivot_percentages.txt";

            try
            {
                // Validate input file existence
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load workbook
                Workbook workbook = new Workbook(inputPath);

                // Collect raw percentage strings from all pivot tables in the workbook
                List<string> rawPercentages = new List<string>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Skip worksheets without pivot tables
                    if (sheet.PivotTables == null || sheet.PivotTables.Count == 0)
                        continue;

                    foreach (PivotTable pivotTable in sheet.PivotTables)
                    {
                        // Iterate over all row fields
                        foreach (PivotField rowField in pivotTable.RowFields)
                        {
                            // Each row field has a collection of pivot items
                            PivotItemCollection items = rowField.PivotItems;
                            if (items == null) continue;

                            for (int i = 0; i < items.Count; i++)
                            {
                                // Get the raw string value without any additional formatting
                                string rawValue = items[i].GetStringValue();

                                // Filter only percentage-like strings (contain % sign)
                                if (!string.IsNullOrEmpty(rawValue) && rawValue.Contains("%"))
                                {
                                    rawPercentages.Add(rawValue);
                                }
                            }
                        }

                        // Also check column fields (they can contain percentages)
                        foreach (PivotField columnField in pivotTable.ColumnFields)
                        {
                            PivotItemCollection items = columnField.PivotItems;
                            if (items == null) continue;

                            for (int i = 0; i < items.Count; i++)
                            {
                                string rawValue = items[i].GetStringValue();
                                if (!string.IsNullOrEmpty(rawValue) && rawValue.Contains("%"))
                                {
                                    rawPercentages.Add(rawValue);
                                }
                            }
                        }
                    }
                }

                // If no percentages were found, inform the user
                if (rawPercentages.Count == 0)
                {
                    Console.WriteLine("No percentage values were found in any pivot items.");
                }
                else
                {
                    // Write raw percentages to the output file, one per line
                    File.WriteAllLines(outputPath, rawPercentages);
                    Console.WriteLine($"Extracted {rawPercentages.Count} raw percentage strings.");
                    Console.WriteLine($"Results saved to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and display details
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}