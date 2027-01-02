using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Define file paths
        string inputPath = "CurrencyData.xlsx";
        string outputPath = "CurrencyData_Output.xlsx";

        // Ensure the input workbook exists; if not, create a sample workbook
        if (!File.Exists(inputPath))
        {
            CreateSampleWorkbook(inputPath);
            Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputPath)}'.");
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Target cell containing the formatted currency string (e.g., A1)
            Cell sourceCell = cells["A1"];

            // Retrieve the formatted string as displayed in Excel
            // StringValue returns the value formatted according to the cell's style
            string formattedString = sourceCell.StringValue;
            Console.WriteLine($"Formatted string in {sourceCell.Name}: \"{formattedString}\"");

            // Parse the numeric value from the formatted string
            // Use NumberStyles.Currency to allow currency symbols, group separators, etc.
            // Adjust the culture if your data uses a different locale
            CultureInfo culture = CultureInfo.GetCultureInfo("en-US");
            if (!double.TryParse(formattedString, NumberStyles.Currency, culture, out double numericValue))
            {
                Console.WriteLine($"Failed to parse numeric value from \"{formattedString}\" using culture {culture.Name}.");
                return;
            }

            Console.WriteLine($"Parsed numeric value: {numericValue}");

            // Store the numeric value in the adjacent cell (e.g., B1)
            Cell targetCell = cells["B1"];
            targetCell.PutValue(numericValue);

            // Optionally set a simple number format for the target cell
            Style style = targetCell.GetStyle();
            style.Number = 2; // 2 = "0.00"
            targetCell.SetStyle(style);

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved with numeric value in adjacent cell at '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <summary>
    /// Creates a sample workbook with a currency-formatted cell for demonstration purposes.
    /// </summary>
    /// <param name="path">File path where the workbook will be saved.</param>
    private static void CreateSampleWorkbook(string path)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        Cells cells = ws.Cells;

        // Set a raw numeric value
        Cell cell = cells["A1"];
        cell.PutValue(1234.56);

        // Apply a currency number format (e.g., $1,234.56)
        Style style = cell.GetStyle();
        style.Number = 164; // Built‑in format "$#,##0.00_);[Red]($#,##0.00)"
        cell.SetStyle(style);

        wb.Save(path);
    }
}