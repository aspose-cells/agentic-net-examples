// Title: Replace 'Pending' with 'Completed' in Excel range D5:D25 using Aspose.Cells FindOptions in C#
// Common Searches: C# Aspose.Cells find and replace text within a specific range D5:D25 | How to update cells containing 'Pending' to 'Completed' in a defined column range using Aspose.Cells | Aspose.Cells FindOptions example for limited range replacement in an .xlsx file | C# code to change text in column D rows 5 through 25 with Aspose.Cells | Replace specific cell values in Excel using FindOptions with Aspose.Cells C#
// Tags: Aspose.Cells FindOptions replace text | C# Excel range find and replace | Aspose.Cells update cells in specific range | Excel .xlsx find replace using Aspose.Cells | C# replace cell values with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFindReplaceDemo
{
    // The sample loads an input.xlsx workbook, defines the cell range D5:D25, and uses Aspose.Cells FindOptions to locate every occurrence of the text "Pending" within that range. Each matching cell is updated to "Completed" and a counter tracks the replacements. After processing, the workbook is saved as output.xlsx, with the output directory created if needed, and the total number of modified cells is reported.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the target range D5:D25 (zero‑based indices)
                const int targetColumn = 3; // Column D
                const int startRow = 4;     // Row 5
                const int endRow = 24;      // Row 25

                // Use default FindOptions (no unsupported properties are set)
                FindOptions findOptions = new FindOptions();

                // Start searching from the first cell of the range
                Cell startCell = worksheet.Cells[startRow, targetColumn];
                Cell foundCell = worksheet.Cells.Find("Pending", startCell, findOptions);

                int replaceCount = 0;

                while (foundCell != null)
                {
                    // Ensure the found cell is still within D5:D25
                    if (foundCell.Column != targetColumn ||
                        foundCell.Row < startRow ||
                        foundCell.Row > endRow)
                    {
                        break;
                    }

                    // Replace the value
                    foundCell.PutValue("Completed");
                    replaceCount++;

                    // Continue searching from the next cell after the current one
                    // If FindNext is unavailable, fall back to Find with an updated start cell
                    Cell nextStart = worksheet.Cells[foundCell.Row, foundCell.Column + 1];
                    if (nextStart.Column > targetColumn)
                    {
                        // Move to the next row within the range
                        int nextRow = foundCell.Row + 1;
                        if (nextRow > endRow) break;
                        nextStart = worksheet.Cells[nextRow, targetColumn];
                    }

                    foundCell = worksheet.Cells.Find("Pending", nextStart, findOptions);
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Replacement complete. Total cells updated: {replaceCount}");
                Console.WriteLine($"Modified workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
