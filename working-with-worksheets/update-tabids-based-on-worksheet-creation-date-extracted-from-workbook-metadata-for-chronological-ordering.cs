using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace UpdateWorksheetTabIds
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects two arguments:
        /// 1. Path to the input workbook (any format supported by Aspose.Cells)
        /// 2. Path where the updated workbook will be saved.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: UpdateWorksheetTabIds <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                WorksheetCollection sheets = workbook.Worksheets;

                // List to hold worksheet together with its creation date and original index
                var sheetInfoList = new List<(Worksheet sheet, DateTime creationDate, int originalIndex)>();

                for (int i = 0; i < sheets.Count; i++)
                {
                    Worksheet ws = sheets[i];
                    DateTime creationDate = DateTime.MaxValue; // default if not found

                    // Attempt to read a custom property named "CreationDate"
                    try
                    {
                        var prop = ws.CustomProperties["CreationDate"];
                        if (prop != null)
                        {
                            object rawValue = prop.Value ?? prop.StringValue;
                            if (rawValue is DateTime dt)
                            {
                                creationDate = dt;
                            }
                            else if (rawValue is string s && DateTime.TryParse(s, out DateTime parsed))
                            {
                                creationDate = parsed;
                            }
                            else if (rawValue is double oa && oa > 0)
                            {
                                // OLE Automation date
                                creationDate = DateTime.FromOADate(oa);
                            }
                        }
                    }
                    catch
                    {
                        // Property not present or other error – keep default MaxValue
                    }

                    sheetInfoList.Add((ws, creationDate, i));
                }

                // Sort by creation date (ascending). Preserve original order when dates are equal.
                var sortedSheets = sheetInfoList
                    .OrderBy(info => info.creationDate)
                    .ThenBy(info => info.originalIndex)
                    .ToList();

                // Assign new TabId values sequentially starting from 1
                for (int idx = 0; idx < sortedSheets.Count; idx++)
                {
                    Worksheet ws = sortedSheets[idx].sheet;
                    ws.TabId = idx + 1;
                    Console.WriteLine($"Worksheet '{ws.Name}' assigned TabId {ws.TabId} (CreationDate: {(sortedSheets[idx].creationDate == DateTime.MaxValue ? "N/A" : sortedSheets[idx].creationDate.ToString("u"))})");
                }

                // Save the updated workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated TabIds to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}