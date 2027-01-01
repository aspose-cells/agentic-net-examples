// Title: How to remove asterisk (*) characters from all cells in a specific named range using Aspose.Cells for .NET (C#)
// Common Searches: C# code to delete asterisk characters from a named range in an Excel file with Aspose.Cells | replace * symbol in cells of a named range using Aspose.Cells .NET library | remove specific characters from string cells within a named range in C# | Aspose.Cells iterate through named range and modify cell values | how to clean up special characters in Excel named ranges programmatically
// Tags: replace asterisk in named range Aspose.Cells | remove specific character from Excel cells C# | named range cell iteration Aspose.Cells | string value modification in workbook cells C# | Aspose.Cells named range manipulation

using System;
using System.IO;
using Aspose.Cells;

namespace ReplaceAsteriskInNamedRange
{
    // The example loads an Excel workbook, accesses a named range, iterates over each cell in that range, and removes any asterisk (*) characters from string cells before saving the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // The name of the named range that should be processed.
            string namedRangeName = "MyRange";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the named range definition (case‑insensitive).
                Name namedRange = workbook.Worksheets.Names[namedRangeName];
                if (namedRange == null)
                {
                    Console.WriteLine($"Named range \"{namedRangeName}\" was not found in the workbook.");
                    return;
                }

                // Get the actual cell range that the name refers to.
                // Use fully qualified type to avoid ambiguity with System.Range.
                Aspose.Cells.Range range = namedRange.GetRange();

                // Iterate through each cell in the range.
                for (int row = 0; row < range.RowCount; row++)
                {
                    for (int col = 0; col < range.ColumnCount; col++)
                    {
                        // Access the cell via the Range indexer.
                        Cell cell = range[row, col];

                        // Process only string cells.
                        if (cell.Type == CellValueType.IsString)
                        {
                            string original = cell.StringValue;
                            if (!string.IsNullOrEmpty(original) && original.Contains("*"))
                            {
                                string replaced = original.Replace("*", string.Empty);
                                cell.PutValue(replaced);
                            }
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"All asterisk characters have been removed from named range \"{namedRangeName}\".");
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
