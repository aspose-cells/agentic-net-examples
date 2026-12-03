// Title: Trim whitespace from all string cells in a CSV file using Aspose.Cells for .NET (C#) and save the cleaned file
// Common Searches: C# Aspose.Cells example to remove leading and trailing spaces from CSV string cells | Trim whitespace in CSV rows with Aspose.Cells Workbook and save as new CSV | How to iterate over the used range and clean string values in a CSV using Aspose.Cells .NET | Save processed CSV with comma separator using TxtSaveOptions in Aspose.Cells C# | Remove extra spaces from CSV data programmatically with Aspose.Cells for .NET
// Tags: trim whitespace csv aspose.cells c# | process string cells used range aspose.cells | save csv txtsaveoptions aspose.cells | remove leading trailing spaces csv aspose.cells | csv data cleaning aspose.cells .net

using System;
using System.IO;
using Aspose.Cells;

// The example loads a CSV file into an Aspose.Cells Workbook, iterates through the used range of the first worksheet, trims leading and trailing spaces from cells that contain string values, updates the cells when changes are detected, and then saves the cleaned workbook back to a CSV file using TxtSaveOptions with a comma separator.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output CSV files.
        // Adjust these paths as needed for your environment.
        string inputCsvPath = "input.csv";
        string outputCsvPath = "output.csv";

        if (!File.Exists(inputCsvPath))
        {
            Console.WriteLine($"Error: Input file \"{inputCsvPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the CSV file into a workbook.
            // Aspose.Cells automatically detects the CSV format based on the file extension.
            Workbook workbook = new Workbook(inputCsvPath);

            // Work with the first worksheet (CSV files contain a single sheet by default).
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Determine the used range.
            int maxRow = cells.MaxDataRow;
            int maxColumn = cells.MaxDataColumn;

            // Iterate over each cell in the used range.
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell cell = cells[row, col];

                    // Process only string cells.
                    if (cell.Type == CellValueType.IsString)
                    {
                        string original = cell.StringValue;
                        if (original != null)
                        {
                            string trimmed = original.Trim();

                            // Update the cell only if trimming changed the value.
                            if (!string.Equals(original, trimmed, StringComparison.Ordinal))
                            {
                                cell.PutValue(trimmed);
                            }
                        }
                    }
                }
            }

            // Prepare save options for CSV output.
            TxtSaveOptions saveOptions = new TxtSaveOptions
            {
                // Ensure the separator is a comma (standard CSV).
                Separator = ',',
                // Optional: keep the default behavior of trimming leading blank rows/columns.
                TrimLeadingBlankRowAndColumn = true,
                // Optional: do not trim trailing blank cells unless you want that behavior.
                TrimTailingBlankCells = false
            };

            // Save the cleaned workbook back to CSV.
            workbook.Save(outputCsvPath, saveOptions);

            Console.WriteLine($"Successfully cleaned \"{inputCsvPath}\" and saved to \"{outputCsvPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the CSV file:");
            Console.WriteLine(ex.Message);
        }
    }
}
