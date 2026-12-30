using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCellTextReplace
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Expected arguments:
        ///   1. Input Excel file path (e.g., input.xlsx)
        ///   2. Target cell address (e.g., A1)
        ///   3. Output Excel file path (e.g., output.xlsx)
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: AsposeCellsCellTextReplace <inputFile> <cellAddress> <outputFile>");
                return;
            }

            string inputPath = args[0];
            string cellAddress = args[1];
            string outputPath = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (you can modify this to target a specific sheet if needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the cell
                Cell cell = worksheet.Cells[cellAddress];

                // Get the formatted (display) text of the cell
                // StringValue returns the value formatted according to the cell's style
                string originalText = cell.StringValue ?? string.Empty;

                Console.WriteLine($"Original formatted text in {cellAddress}: \"{originalText}\"");

                // Replace commas with semicolons
                string modifiedText = originalText.Replace(",", ";");

                Console.WriteLine($"Modified text: \"{modifiedText}\"");

                // Write the modified string back to the same cell
                // PutValue stores the value as a string; the existing style (if any) will still apply
                cell.PutValue(modifiedText);

                // Save the workbook to the specified output path
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}