using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWorksheetAccess
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Demonstrates how to access a worksheet by its zero‑based index using Aspose.Cells for .NET.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line argument: full path to the Excel file to be processed.
        /// If omitted, the program looks for "Sample.xlsx" in the same directory as the executable.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the input file path.
            string inputFilePath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputFilePath = args[0];
            }
            else
            {
                // Use a default file name located beside the executable.
                string exeDirectory = AppDomain.CurrentDomain.BaseDirectory;
                inputFilePath = Path.Combine(exeDirectory, "Sample.xlsx");
            }

            // Validate that the file exists before attempting to load it.
            if (!File.Exists(inputFilePath))
            {
                Console.Error.WriteLine($"Error: The file \"{inputFilePath}\" does not exist.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook from the specified file.
                // Constructor signature: public Workbook(string fileName)
                Workbook workbook = new Workbook(inputFilePath);

                // Access the worksheet collection.
                // Property signature: public WorksheetCollection Worksheets { get; }
                WorksheetCollection worksheets = workbook.Worksheets;

                // Ensure that the workbook contains at least one worksheet.
                if (worksheets.Count == 0)
                {
                    Console.Error.WriteLine("Error: The workbook does not contain any worksheets.");
                    Environment.Exit(1);
                }

                // Access a worksheet by its zero‑based index.
                // Indexer signature: public Worksheet this[int index] { get; }
                int targetIndex = 0; // Change this value to access a different sheet.
                if (targetIndex < 0 || targetIndex >= worksheets.Count)
                {
                    Console.Error.WriteLine($"Error: Index {targetIndex} is out of range. Worksheet count: {worksheets.Count}.");
                    Environment.Exit(1);
                }

                Worksheet worksheet = worksheets[targetIndex];

                // Assign the worksheet to a variable (already done) and demonstrate usage.
                Console.WriteLine($"Successfully accessed worksheet at index {targetIndex}.");
                Console.WriteLine($"Worksheet Name: {worksheet.Name}");
                Console.WriteLine($"Number of rows with data: {worksheet.Cells.MaxDataRow + 1}");
                Console.WriteLine($"Number of columns with data: {worksheet.Cells.MaxDataColumn + 1}");

                // Example: read a value from cell A1 (row 0, column 0) if it exists.
                if (worksheet.Cells.MaxDataRow >= 0 && worksheet.Cells.MaxDataColumn >= 0)
                {
                    object cellValue = worksheet.Cells[0, 0].Value;
                    Console.WriteLine($"Value in cell A1: {(cellValue ?? "null")}");
                }

                // Optionally, save a copy of the workbook to demonstrate that the object remains functional.
                string outputPath = Path.Combine(Path.GetDirectoryName(inputFilePath) ?? "", "Copy_" + Path.GetFileName(inputFilePath));
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved as copy to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and report them.
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}