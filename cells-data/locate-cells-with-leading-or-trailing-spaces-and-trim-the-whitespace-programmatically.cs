// Title: Trim leading and trailing spaces from string cells in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells remove whitespace from cell values in an existing XLSX file | programmatically trim spaces in Excel cells using Aspose.Cells .NET API | iterate through used range and update string cells with trimmed text Aspose.Cells C# | how to clean up leading and trailing spaces in Excel workbook using Aspose.Cells library | save workbook after trimming cell strings with Aspose.Cells for .NET
// Tags: trim whitespace string cells Aspose.Cells | process used range Excel workbook C# | remove leading and trailing spaces cell values Aspose.Cells | save trimmed workbook Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace TrimCellWhitespace
{
    // The example loads an XLSX file with Aspose.Cells, iterates each worksheet's used range, trims leading and trailing whitespace from string cells, writes back only changed values, and saves the cleaned workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output_trimmed.xlsx";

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
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning the entire sheet
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // If the sheet is empty, skip it
                    if (maxRow < 0 || maxCol < 0)
                        continue;

                    // Loop through each cell in the used range
                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only string cells (including empty strings)
                            if (cell.Type == CellValueType.IsString)
                            {
                                string original = cell.StringValue;

                                // Null check (Aspose may return null for empty cells)
                                if (original == null)
                                    continue;

                                // Trim leading and trailing whitespace
                                string trimmed = original.Trim();

                                // If trimming changed the value, write it back
                                if (!original.Equals(trimmed, StringComparison.Ordinal))
                                {
                                    cell.PutValue(trimmed);
                                    Console.WriteLine($"Trimmed cell {sheet.Name}!{cell.Name}: \"{original}\" -> \"{trimmed}\"");
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with trimmed whitespace to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
