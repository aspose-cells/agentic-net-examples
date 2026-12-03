// Title: Replace #DIV/0! Errors with Zero in an Excel Workbook Using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells replace division by zero error #DIV/0! with 0 in Excel file | How to detect and fix #DIV/0! cells using Aspose.Cells .NET | Iterate through worksheets and change #DIV/0! error values to zero with Aspose.Cells | Aspose.Cells calculate formulas then replace #DIV/0! errors programmatically | Set zero for cells that contain #DIV/0! error in a C# Aspose.Cells workbook
// Tags: replace #DIV/0! error Aspose.Cells | Aspose.Cells error value detection | set zero for error cells C# | calculate workbook formulas Aspose.Cells | iterate worksheets Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsDivZeroFix
{
    // The C# program loads an Excel workbook with Aspose.Cells, forces formula calculation, scans each used cell across all worksheets, identifies cells whose value type is an error and whose string value equals "#DIV/0!", replaces those errors with 0, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            // You can change these paths as needed or pass them via command‑line arguments.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // If arguments are provided, use them.
            if (args.Length >= 1)
                inputPath = args[0];
            if (args.Length >= 2)
                outputPath = args[1];

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Ensure all formulas are evaluated so that error values are materialized.
                workbook.CalculateFormula();

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning the entire sheet.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Check if the cell contains an error value.
                            if (cell.Type == CellValueType.IsError)
                            {
                                // Aspose.Cells represents error values as strings like "#DIV/0!".
                                // Replace only the division‑by‑zero error.
                                if (cell.StringValue == "#DIV/0!")
                                {
                                    // Replace the error with zero.
                                    cell.PutValue(0);
                                    Console.WriteLine($"Replaced #DIV/0! at {cell.Name} in sheet \"{sheet.Name}\" with 0.");
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Modified file saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors.
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
