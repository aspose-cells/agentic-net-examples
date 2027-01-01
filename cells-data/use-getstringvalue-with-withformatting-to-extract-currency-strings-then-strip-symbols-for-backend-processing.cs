using Aspose.Cells;
using System;
using System.IO;
using System.Text.RegularExpressions;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file '{inputPath}' not found.");
            return;
        }

        Workbook workbook;
        try
        {
            // Load the workbook
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // Access the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Example: process cell B2 which contains a currency formatted value
        Cell cell = sheet.Cells["B2"];

        // Get the displayed string with formatting (e.g., "$1,234.56")
        string formattedValue = cell.StringValue; // returns value as shown in Excel

        // Strip currency symbols and any non‑numeric characters except decimal separator and minus sign
        string numericString = Regex.Replace(formattedValue, @"[^\d\.,-]", "");

        // Remove thousand separators (assuming ',' as thousand separator)
        numericString = numericString.Replace(",", "");

        // Convert to decimal for backend processing
        if (decimal.TryParse(numericString, out decimal amount))
        {
            Console.WriteLine($"Parsed amount: {amount}");
        }
        else
        {
            Console.WriteLine("Failed to parse currency value.");
        }

        try
        {
            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}