// Title: C# example: Load a CSV with Aspose.Cells, delete rows where the first column is empty, and save the cleaned file
// Common Searches: how to delete rows with empty first column from a CSV using Aspose.Cells in C# | Aspose.Cells C# code to filter out blank rows in a CSV file | remove rows with null values in first column when processing CSV with Aspose.Cells .NET | C# load CSV with TxtLoadOptions and save after cleaning empty rows using Aspose.Cells | trim leading blank rows and columns while exporting CSV with Aspose.Cells
// Tags: Aspose.Cells remove empty rows CSV | TxtLoadOptions CSV loading C# | TxtSaveOptions CSV export UTF-8 | delete row based on first column Aspose.Cells | filter blank rows CSV Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

// The program loads a CSV file using Aspose.Cells TxtLoadOptions, iterates from the last used row upward, deletes any row whose first cell is null, empty, or whitespace, and then saves the cleaned workbook back to CSV with TxtSaveOptions preserving the comma separator, trimming leading blanks, and using UTF‑8 encoding.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If arguments are provided, use them; otherwise use default names in the executable directory.
        string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.csv");
        string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.csv");

        // Validate input file existence.
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the CSV file into a workbook.
            // Using TxtLoadOptions ensures proper CSV handling (comma separator, text qualifier, etc.).
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                Separator = ',',          // Standard CSV separator
                HasTextQualifier = true, // Respect quoted fields
                TextQualifier = '\"'     // Default text qualifier
            };

            Workbook workbook = new Workbook(inputPath, loadOptions);
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Determine the last used row.
            int maxRow = cells.MaxDataRow;

            // Delete rows where the first column (column index 0) is empty.
            // Iterate from bottom to top to avoid index shifting after deletions.
            for (int row = maxRow; row >= 0; row--)
            {
                Cell firstCell = cells[row, 0];
                // Consider a cell empty if it is null, has no value, or its string representation is whitespace.
                bool isEmpty = firstCell == null ||
                               firstCell.Type == CellValueType.IsNull ||
                               string.IsNullOrWhiteSpace(firstCell.StringValue);

                if (isEmpty)
                {
                    cells.DeleteRow(row);
                }
            }

            // Save the modified workbook back to CSV.
            TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                // Ensure leading blank rows/columns are trimmed (default true) but set explicitly for clarity.
                TrimLeadingBlankRowAndColumn = true,
                // Keep the same separator as the input.
                Separator = ',',
                // Preserve UTF-8 encoding.
                Encoding = System.Text.Encoding.UTF8
            };

            workbook.Save(outputPath, saveOptions);
            Console.WriteLine($"Processing complete. Output saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
