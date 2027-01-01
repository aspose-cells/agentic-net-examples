// Title: Truncate Excel cell strings longer than 50 characters with Aspose.Cells for .NET (C#)
// Common Searches: C# code to cut off cell text after 50 characters using Aspose.Cells | Aspose.Cells iterate through used range and shorten long string values | How to limit string length in Excel cells when saving with Aspose.Cells | Remove excess characters from Excel cell values in a .xlsx file via C# | Aspose.Cells truncate cell content exceeding a specific length
// Tags: truncate cell string Aspose.Cells C# | limit Excel cell text length .NET | iterate used range cells Aspose.Cells | substring cell value before saving workbook | process string cells in .xlsx with Aspose | save modified workbook after text truncation

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsTruncateDemo
{
    // The example loads an XLSX workbook, walks each worksheet's used range, checks every string cell, truncates values longer than 50 characters to the first 50 characters, and saves the updated workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // Adjust these paths as needed; they must point to existing files for input.
            string inputPath = "input.xlsx";
            string outputPath = "output_truncated.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning empty cells.
                    int maxRow = cells.MaxDataRow;
                    int maxColumn = cells.MaxDataColumn;

                    // If the sheet is completely empty, skip it.
                    if (maxRow < 0 || maxColumn < 0)
                        continue;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxColumn; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only cells that contain string data.
                            if (cell.Type == CellValueType.IsString)
                            {
                                string original = cell.StringValue ?? string.Empty;

                                if (original.Length > 50)
                                {
                                    string truncated = original.Substring(0, 50);
                                    cell.PutValue(truncated);
                                }
                            }
                        }
                    }
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Truncated workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
