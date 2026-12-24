using System;
using System.IO;
using Aspose.Cells;

namespace MaskConfidentialInNamedRange
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Name of the named range that should be scanned.
            string namedRangeName = "SensitiveData";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook.
                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine($"Failed to load workbook: {loadEx.Message}");
                    return;
                }

                // Retrieve the named range.
                // GetRangeByName returns an Aspose.Cells.Range object that represents the cells of the named range.
                Aspose.Cells.Range namedRange = workbook.Worksheets.GetRangeByName(namedRangeName);
                if (namedRange == null)
                {
                    Console.WriteLine($"Error: Named range \"{namedRangeName}\" was not found in the workbook.");
                    return;
                }

                // Iterate through each cell in the range.
                for (int row = 0; row < namedRange.RowCount; row++)
                {
                    for (int col = 0; col < namedRange.ColumnCount; col++)
                    {
                        // Get the cell object; GetCellOrNull returns null if the cell does not exist.
                        Cell cell = namedRange.GetCellOrNull(row, col);
                        if (cell == null)
                            continue;

                        // Retrieve the cell's displayed text.
                        string cellText = cell.StringValue ?? string.Empty;

                        // Check if the cell contains the word "confidential" (case‑insensitive).
                        if (cellText.IndexOf("confidential", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            // Mask the entire cell content.
                            cell.PutValue("*****");
                            Console.WriteLine($"Masked cell {cell.Name} (original value: \"{cellText}\").");
                        }
                    }
                }

                // Save the modified workbook.
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Processing complete. Modified file saved as \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}