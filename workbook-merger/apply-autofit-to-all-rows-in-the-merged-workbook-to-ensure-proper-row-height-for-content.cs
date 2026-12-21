// Title: How to auto‑fit all rows in every worksheet of a merged Excel workbook using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells autofit rows in all worksheets after merging workbooks | auto adjust row height for each sheet in a combined Excel file using Aspose.Cells | apply AutoFitRow to entire workbook programmatically with Aspose.Cells .NET | set row height automatically for merged workbook using Aspose.Cells C# | iterate worksheets and autofit rows in Aspose.Cells after workbook merge
// Tags: Aspose.Cells AutoFitRow all worksheets | auto‑fit row height merged workbook .NET | C# iterate worksheets autofit rows | Excel workbook merge row height adjustment | Aspose.Cells row height auto sizing

using System;
using System.IO;
using Aspose.Cells;

namespace AutoFitRowsInMergedWorkbook
{
    // The example loads a merged Excel workbook, loops through each worksheet, determines the data range, and calls sheet.AutoFitRow(0, maxRow, 0, maxColumn) to automatically adjust row heights for all rows containing data before saving the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output workbook path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: AutoFitRowsInMergedWorkbook <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the merged workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");
                    Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");

                    // Iterate through each worksheet and autofit all rows
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Determine the range that contains data
                        int maxRow = sheet.Cells.MaxDataRow;          // zero‑based index of the last row with data
                        int maxColumn = sheet.Cells.MaxDataColumn;    // zero‑based index of the last column with data

                        // If the sheet is empty, skip autofit
                        if (maxRow < 0 || maxColumn < 0)
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\" is empty. Skipping.");
                            continue;
                        }

                        // Autofit rows from the first row (0) to the last data row,
                        // considering all columns from the first column (0) to the last data column.
                        // This uses the overload: AutoFitRow(int startRow, int endRow, int startColumn, int endColumn)
                        sheet.AutoFitRow(0, maxRow, 0, maxColumn);
                        Console.WriteLine($"AutoFit applied to rows 0‑{maxRow} in worksheet \"{sheet.Name}\".");
                    }

                    // Save the modified workbook
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved with autofitted rows to \"{outputPath}\".");
                }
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
