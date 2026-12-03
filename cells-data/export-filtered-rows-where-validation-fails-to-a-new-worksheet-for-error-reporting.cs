// Title: Create an error‑report worksheet by exporting rows that fail numeric range validation with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export rows that do not meet numeric range validation to a separate worksheet | How to generate an error report sheet for invalid Excel rows using Aspose.Cells in .NET | Aspose.Cells copy rows with validation errors to a new worksheet and remove empty sheet | Save rows failing column B validation to an "ErrorReport" sheet with Aspose.Cells C# | Export invalid data rows to a new worksheet in an Excel file using Aspose.Cells API
// Tags: copy rows with validation errors Aspose.Cells | create error report sheet Aspose.Cells | numeric range check column B Aspose.Cells | remove empty worksheet after validation Aspose.Cells | Aspose.Cells worksheet manipulation C#

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, validates that each cell in column B contains a numeric value between 1 and 100, copies the header and any rows that violate the rule to a newly added worksheet named ErrorReport, deletes the sheet when no violations are found, and saves the modified workbook as a new file.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (adjust as needed)
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet dataSheet = workbook.Worksheets[0];
            Cells dataCells = dataSheet.Cells;

            // Prepare (or replace) the error reporting worksheet
            const string errorSheetName = "ErrorReport";
            Worksheet existingErrorSheet = workbook.Worksheets[errorSheetName];
            int errorSheetIndex;

            if (existingErrorSheet != null)
            {
                // Remove existing sheet
                errorSheetIndex = workbook.Worksheets.IndexOf(existingErrorSheet);
                workbook.Worksheets.RemoveAt(errorSheetIndex);
            }

            // Add a fresh error sheet
            errorSheetIndex = workbook.Worksheets.Add();
            Worksheet errorSheet = workbook.Worksheets[errorSheetIndex];
            errorSheet.Name = errorSheetName;
            Cells errorCells = errorSheet.Cells;

            // Copy header row (row 0) from data sheet to error sheet
            int headerRow = 0;
            errorCells.CopyRow(dataCells, headerRow, 0);

            // Destination row index in the error sheet (start after header)
            int errorDestRow = 1;

            // Example validation: Column B (index 1) must be a number between 1 and 100 (inclusive)
            int validationColumnIndex = 1; // B column
            double minAllowed = 1;
            double maxAllowed = 100;

            // Iterate through data rows (skip header)
            for (int row = dataCells.MinRow + 1; row <= dataCells.MaxRow; row++)
            {
                Cell cell = dataCells[row, validationColumnIndex];
                bool isValid = true;

                // Check if the cell contains a numeric value
                if (cell.Type == CellValueType.IsNumeric)
                {
                    double val = cell.DoubleValue;
                    if (val < minAllowed || val > maxAllowed)
                    {
                        isValid = false;
                    }
                }
                else
                {
                    // Non‑numeric values are considered invalid for this rule
                    isValid = false;
                }

                if (!isValid)
                {
                    // Copy the entire row to the error sheet
                    errorCells.CopyRow(dataCells, row, errorDestRow);
                    errorDestRow++;
                }
            }

            // If no errors were found, optionally remove the empty error sheet
            if (errorDestRow == 1)
            {
                Console.WriteLine("No validation errors found. Removing empty error sheet.");
                workbook.Worksheets.RemoveAt(errorSheetIndex);
            }
            else
            {
                Console.WriteLine($"Validation errors exported to worksheet \"{errorSheetName}\".");
            }

            // Ensure output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook with the error report
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
