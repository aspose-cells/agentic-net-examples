using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPlaceholderReplace
{
    class Program
    {
        /// <summary>
        /// Reads a cell's formatted string, replaces placeholder tokens, and writes the updated string back to the cell.
        /// </summary>
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (you can change the index or name as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Target cell address (e.g., "A1")
                const string cellAddress = "A1";

                // Get the cell object
                Cell cell = worksheet.Cells[cellAddress];

                // -----------------------------------------------------------------
                // 1. Read the cell's formatted string.
                //    Cell.StringValue returns the string representation of the cell
                //    after applying its number format, date format, etc.
                // -----------------------------------------------------------------
                string originalFormattedString = cell.StringValue;
                Console.WriteLine($"Original formatted value in {cellAddress}: \"{originalFormattedString}\"");

                // -----------------------------------------------------------------
                // 2. Replace placeholder tokens.
                //    For demonstration we replace two common placeholders:
                //      {Name} -> "John Doe"
                //      {Date} -> current date in "yyyy-MM-dd" format
                // -----------------------------------------------------------------
                string updatedString = originalFormattedString
                    .Replace("{Name}", "John Doe")
                    .Replace("{Date}", DateTime.Now.ToString("yyyy-MM-dd"));

                Console.WriteLine($"Updated string to write back: \"{updatedString}\"");

                // -----------------------------------------------------------------
                // 3. Write the updated string back to the same cell.
                //    Use PutValue with isConverted = false to keep the value as a string
                //    and setStyle = false because we do not want to alter the cell's style.
                // -----------------------------------------------------------------
                cell.PutValue(updatedString, false, false);

                // Optional: Recalculate formulas in the workbook (if any)
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}