// Title: Read numeric cells from an Apple Numbers (.numbers) file and compute their average with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells example to load a .numbers file and calculate the average of numeric cells | How to iterate through all worksheets in an Apple Numbers workbook using Aspose.Cells .NET | Compute mean of numeric values in a Numbers spreadsheet with LoadFormat.Numbers in C# | Read numeric cells from a .numbers document and get their average using Aspose.Cells | Aspose.Cells .NET calculate average of numeric cells across all sheets in an Apple Numbers file
// Tags: load Apple Numbers workbook Aspose.Cells | enumerate numeric cells Aspose.Cells C# | calculate average spreadsheet values Aspose.Cells | process .numbers files with Aspose.Cells .NET | iterate worksheets Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Numbers;

namespace AsposeCellsAverageNumbers
{
    // The C# program loads an Apple Numbers (.numbers) workbook using Aspose.Cells LoadOptions with LoadFormat.Numbers, walks through every worksheet and cell, identifies numeric cells, sums their values, computes the average, and writes the result or a no‑data message to the console while handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path.
            // If a path is supplied as a command‑line argument it is used,
            // otherwise a default file name "input.numbers" in the current directory is assumed.
            string inputPath = args.Length > 0 ? args[0] : "input.numbers";

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Configure load options for Apple Numbers files.
                // LoadFormat.Numbers tells Aspose.Cells to treat the file as an Apple Numbers document.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Numbers);

                // Load the workbook using the specified options.
                Workbook workbook = new Workbook(inputPath, loadOptions);

                double sum = 0.0;
                long count = 0;

                // Iterate through every worksheet in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the Cells collection of the current worksheet.
                    Cells cells = sheet.Cells;

                    // Iterate over all used cells. Using the EnumerateNonEmpty method is efficient,
                    // but for completeness we walk the entire Cells collection.
                    foreach (Cell cell in cells)
                    {
                        // Check whether the cell contains a numeric value.
                        // CellValueType.IsNumeric covers both integer and floating‑point numbers.
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            sum += cell.DoubleValue;
                            count++;
                        }
                    }
                }

                if (count == 0)
                {
                    Console.WriteLine("No numeric cells were found in the spreadsheet.");
                }
                else
                {
                    double average = sum / count;
                    Console.WriteLine($"Average of {count} numeric cell{(count == 1 ? "" : "s")}: {average}");
                }
            }
            catch (Exception ex)
            {
                // Any exception (e.g., unsupported format, corrupted file) is reported to the console.
                Console.WriteLine("An error occurred while processing the spreadsheet:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
