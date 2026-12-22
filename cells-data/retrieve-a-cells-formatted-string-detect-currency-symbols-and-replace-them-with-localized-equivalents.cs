using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Mapping of currency symbols to their localized equivalents
            var currencyMap = new Dictionary<string, string>
            {
                { "$", "USD" },
                { "€", "EUR" },
                { "£", "GBP" },
                { "¥", "JPY" }
            };

            // Iterate through all used cells in the worksheet
            foreach (Cell cell in worksheet.Cells)
            {
                // Retrieve the cell's formatted string (default formatting)
                string formattedValue = cell.StringValue;

                // Replace any currency symbols found with the localized equivalents
                string replacedValue = ReplaceCurrencySymbols(formattedValue, currencyMap);

                // If a replacement occurred, write the new string back to the cell
                if (!string.Equals(formattedValue, replacedValue, StringComparison.Ordinal))
                {
                    // Preserve the original style by only changing the value
                    cell.PutValue(replacedValue);
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            // Handle unexpected errors gracefully
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // Helper method to replace currency symbols based on the provided map
    static string ReplaceCurrencySymbols(string input, Dictionary<string, string> map)
    {
        foreach (var kvp in map)
        {
            input = input.Replace(kvp.Key, kvp.Value);
        }
        return input;
    }
}