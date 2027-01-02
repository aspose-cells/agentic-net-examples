using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths can be supplied via command‑line arguments.
        // If not supplied, default names are used.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Define source (date) column and target column for ISO strings.
            // Adjust these indices if your data resides in different columns.
            const int sourceColumnIndex = 0; // Column A
            const int targetColumnIndex = 1; // Column B

            // Determine the last row that contains data.
            int lastRow = cells.MaxDataRow;

            // Prepare a text style for the ISO output (so Excel treats it as plain text).
            Style isoTextStyle = workbook.CreateStyle();
            isoTextStyle.Number = 49; // Built‑in text format.

            for (int row = 0; row <= lastRow; row++)
            {
                try
                {
                    Cell sourceCell = cells[row, sourceColumnIndex];
                    if (sourceCell == null)
                    {
                        continue;
                    }

                    // Retrieve the raw string as displayed in Excel.
                    string rawString = sourceCell.StringValue;

                    // Try to obtain a DateTime value.
                    DateTime dateValue;
                    bool gotDate = false;

                    // First, check if the cell's style indicates a date format.
                    if (sourceCell.GetStyle().IsDateTime)
                    {
                        // Use the DateTimeValue property for date cells.
                        dateValue = sourceCell.DateTimeValue;
                        gotDate = true;
                    }
                    else
                    {
                        // Fallback: attempt to parse the raw string using the current culture.
                        if (DateTime.TryParse(rawString, CultureInfo.CurrentCulture, DateTimeStyles.None, out dateValue))
                        {
                            gotDate = true;
                        }
                    }

                    if (gotDate)
                    {
                        // Convert to ISO 8601 format (yyyy-MM-ddTHH:mm:ss).
                        string isoString = dateValue.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);

                        // Write the ISO string to the target column.
                        Cell targetCell = cells[row, targetColumnIndex];
                        targetCell.PutValue(isoString);
                        targetCell.SetStyle(isoTextStyle);
                    }
                    else
                    {
                        Console.WriteLine($"Row {row + 1}: Unable to interpret cell {sourceCell.Name} as a date. Raw value: '{rawString}'.");
                    }
                }
                catch (Exception rowEx)
                {
                    Console.WriteLine($"Row {row + 1}: Error processing cell. {rowEx.Message}");
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Processing completed successfully. Output saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An unexpected error occurred: {ex.Message}");
        }
    }
}