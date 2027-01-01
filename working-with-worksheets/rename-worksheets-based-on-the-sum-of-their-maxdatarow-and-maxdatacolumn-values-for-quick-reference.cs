using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace WorksheetRenamer
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Expected usage:
        ///   WorksheetRenamer.exe &lt;inputWorkbookPath&gt; [outputWorkbookPath]
        /// If output path is omitted, the input file will be overwritten after renaming.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Error: No input workbook path provided.");
                    Console.WriteLine("Usage: WorksheetRenamer.exe <inputWorkbookPath> [outputWorkbookPath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputPath = args.Length > 1 ? args[1] : inputPath;

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                WorksheetCollection sheets = workbook.Worksheets;

                // Keep track of generated names to avoid duplicates
                HashSet<string> usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                foreach (Worksheet sheet in sheets)
                {
                    try
                    {
                        // Retrieve max data row/column; -1 indicates no data, treat as 0 for sum calculation
                        int maxRow = sheet.Cells.MaxDataRow;
                        int maxCol = sheet.Cells.MaxDataColumn;

                        int safeRow = maxRow < 0 ? 0 : maxRow;
                        int safeCol = maxCol < 0 ? 0 : maxCol;

                        int sum = safeRow + safeCol;

                        // Build a base name
                        string baseName = $"Sheet_{sum}";

                        // Ensure uniqueness (append a counter if needed)
                        string finalName = baseName;
                        int counter = 1;
                        while (usedNames.Contains(finalName) ||
                               sheets.Any(ws => ws.Name.Equals(finalName, StringComparison.OrdinalIgnoreCase)))
                        {
                            finalName = $"{baseName}_{counter}";
                            counter++;
                        }

                        // Apply the new name
                        sheet.Name = finalName;
                        usedNames.Add(finalName);

                        Console.WriteLine($"Renamed worksheet to \"{finalName}\" (MaxRow={maxRow}, MaxCol={maxCol}, Sum={sum})");
                    }
                    catch (Exception exSheet)
                    {
                        Console.WriteLine($"Error processing worksheet \"{sheet.Name}\": {exSheet.Message}");
                    }
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}