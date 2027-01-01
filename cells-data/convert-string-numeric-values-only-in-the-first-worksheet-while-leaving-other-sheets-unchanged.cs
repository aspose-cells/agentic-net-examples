// Title: How to convert string‑formatted numbers to numeric values in the first worksheet of an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert text numbers to numeric only on first sheet | C# change Excel cell type from string to double in first worksheet with Aspose.Cells | Parse string cells as double in the first worksheet using Aspose.Cells .NET | Iterate used range and replace text numeric values in first worksheet Aspose.Cells | Save workbook after converting text numbers to numeric in first worksheet Aspose.Cells
// Tags: first worksheet string to numeric conversion Aspose.Cells | cell type IsString to double Aspose.Cells | invariant culture double parsing Aspose.Cells | used range iteration Aspose.Cells | save workbook after cell conversion .NET

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace ConvertStringNumericInFirstWorksheet
{
    // The example loads an Excel file with Aspose.Cells, checks that the workbook contains at least one worksheet, and processes only the first worksheet. It iterates through the used range, identifies cells whose type is string, trims the text, attempts to parse it as a double using invariant culture, and replaces the string with the numeric value via PutValue. Finally, the modified workbook is saved to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure there is at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: Workbook contains no worksheets.");
                    return;
                }

                // Process only the first worksheet (index 0)
                Worksheet firstSheet = workbook.Worksheets[0];
                Cells cells = firstSheet.Cells;

                // Determine the used range
                int maxRow = cells.MaxDataRow;
                int maxColumn = cells.MaxDataColumn;

                Console.WriteLine($"Processing worksheet \"{firstSheet.Name}\" (Rows: 0-{maxRow}, Columns: 0-{maxColumn})");

                // Iterate through each cell in the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        try
                        {
                            Cell cell = cells[row, col];

                            // Process only cells that currently hold a string value
                            if (cell.Type == CellValueType.IsString)
                            {
                                string raw = cell.StringValue?.Trim() ?? string.Empty;

                                // Attempt to parse the string as a double using invariant culture
                                if (!string.IsNullOrEmpty(raw) &&
                                    double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out double numericValue))
                                {
                                    // Replace the string with its numeric representation
                                    cell.PutValue(numericValue);
                                    Console.WriteLine($"Converted R{row + 1}C{col + 1} \"{raw}\" to numeric {numericValue}");
                                }
                            }
                        }
                        catch (Exception cellEx)
                        {
                            Console.WriteLine($"Cell processing error at R{row + 1}C{col + 1}: {cellEx.Message}");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
