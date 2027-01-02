using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsReplaceComma
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage:
        ///   AsposeCellsReplaceComma.exe <excelFilePath> [cellAddress]
        ///   - excelFilePath : Path to the Excel workbook (required).
        ///   - cellAddress   : Address of the cell to process (optional, default is "A1").
        /// The program reads the formatted text of the specified cell, replaces all commas with semicolons,
        /// writes the modified string back to the same cell, and saves the workbook.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Error: No Excel file path provided.");
                    Console.WriteLine("Usage: AsposeCellsReplaceComma.exe <excelFilePath> [cellAddress]");
                    return;
                }

                string excelPath = args[0];
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                    return;
                }

                // Optional cell address argument; default to A1
                string cellAddress = args.Length > 1 ? args[1] : "A1";

                // Load the workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet worksheet = workbook.Worksheets[0]; // Use the first worksheet

                // Access the target cell
                Cell targetCell = worksheet.Cells[cellAddress];
                if (targetCell == null)
                {
                    Console.WriteLine($"Error: Cell \"{cellAddress}\" could not be found.");
                    return;
                }

                // Retrieve the formatted (display) text of the cell
                // StringValue returns the formatted representation according to the cell's style
                string originalText = targetCell.StringValue;
                Console.WriteLine($"Original formatted text in {cellAddress}: \"{originalText}\"");

                // Replace commas with semicolons
                string modifiedText = originalText.Replace(",", ";");
                Console.WriteLine($"Modified text to be written back: \"{modifiedText}\"");

                // Write the modified string back to the same cell
                // Using PutValue will store the string as a literal value.
                targetCell.PutValue(modifiedText);

                // Optionally, preserve the original style (if any) – the style remains attached to the cell
                // because we only changed the value, not the style.

                // Save the workbook (overwrite the original file)
                workbook.Save(excelPath);
                Console.WriteLine($"Workbook saved successfully to \"{excelPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}