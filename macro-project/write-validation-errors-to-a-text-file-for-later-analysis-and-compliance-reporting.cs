// Title: Create a C# .NET program that scans an Excel workbook with Aspose.Cells and writes all error‑type cells to a validation_errors.txt report
// Common Searches: C# Aspose.Cells scan workbook for #DIV/0! and other error values and export to txt | how to generate a validation error log from an Excel file using Aspose.Cells in .NET | write Excel error cells to a text file with Aspose.Cells C# example | Aspose.Cells detect IsError cells across all worksheets and save report | command line tool for extracting Excel formula errors using Aspose.Cells
// Tags: Aspose.Cells extract error cells C# | write validation error report txt Aspose.Cells | scan worksheets used range for IsError Aspose.Cells | C# generate Excel error log Aspose.Cells | command line Excel validation tool .NET

using System;
using System.IO;
using Aspose.Cells;

namespace ValidationErrorReporter
{
    // The sample validates a command‑line argument, loads the specified Excel file with Aspose.Cells, iterates through every worksheet’s used range, identifies cells whose type is IsError (e.g., #DIV/0!, #N/A), and writes each worksheet name, cell address, and error text to a validation_errors.txt file placed beside the executable. If no error cells are found, a corresponding message is recorded, and any unexpected exceptions are appended to the same report.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ValidationErrorReporter <excel-file-path>");
                return;
            }

            string excelPath = args[0];

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                return;
            }

            // Determine output file path (same folder as the executable)
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "validation_errors.txt");

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Prepare the writer (overwrite any existing file)
                using (StreamWriter writer = new StreamWriter(outputPath, false))
                {
                    writer.WriteLine($"Validation Error Report for \"{Path.GetFileName(excelPath)}\"");
                    writer.WriteLine($"Generated on {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
                    writer.WriteLine(new string('=', 80));
                    writer.WriteLine();

                    bool anyErrors = false;

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;

                        // Determine the used range via max data row/column
                        int maxRow = cells.MaxDataRow;
                        int maxCol = cells.MaxDataColumn;

                        // If the sheet is empty, skip
                        if (maxRow < 0 || maxCol < 0)
                            continue;

                        // Iterate row by row within the used range
                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxCol; col++)
                            {
                                Cell cell = cells[row, col];

                                // Detect error cells by checking the cell type
                                if (cell.Type == CellValueType.IsError)
                                {
                                    anyErrors = true;
                                    string address = cell.Name; // e.g., "B5"
                                    string error = cell.StringValue; // error string like "#DIV/0!"
                                    writer.WriteLine($"Worksheet: \"{sheet.Name}\", Cell: {address}, Error: {error}");
                                }
                            }
                        }
                    }

                    if (!anyErrors)
                    {
                        writer.WriteLine("No validation (error) cells were found in the workbook.");
                    }
                }

                Console.WriteLine($"Validation error report written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Log unexpected exceptions to console and also to the output file for traceability
                Console.WriteLine($"An exception occurred: {ex.Message}");
                try
                {
                    File.AppendAllText(outputPath, $"Exception: {ex}{Environment.NewLine}");
                }
                catch
                {
                    // Swallow any secondary errors while attempting to write the exception details
                }
            }
        }
    }
}
