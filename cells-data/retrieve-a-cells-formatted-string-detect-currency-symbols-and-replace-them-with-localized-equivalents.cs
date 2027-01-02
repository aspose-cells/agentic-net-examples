using System;
using System.Collections.Generic;
using System.Globalization;
using Aspose.Cells;

namespace CurrencySymbolLocalization
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// </summary>
        static void Main(string[] args)
        {
            // Path to the input Excel file. Adjust as needed.
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Target cell address (e.g., "A1").
            const string targetCellAddress = "A1";

            // Load the workbook. Throws if the file does not exist.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load workbook '{inputPath}': {ex.Message}");
                return;
            }

            // Get the first worksheet (index 0). Adjust if you need a different sheet.
            Worksheet worksheet = workbook.Worksheets[0];
            if (worksheet == null)
            {
                Console.Error.WriteLine("Worksheet at index 0 is null.");
                return;
            }

            // Retrieve the cell.
            Cell cell = worksheet.Cells[targetCellAddress];
            if (cell == null)
            {
                Console.Error.WriteLine($"Cell '{targetCellAddress}' not found.");
                return;
            }

            // Get the formatted string value of the cell (includes any currency symbol).
            // Cell.StringValue returns the value formatted according to the cell's style.
            string formattedValue = cell.StringValue;
            Console.WriteLine($"Original formatted value in {targetCellAddress}: {formattedValue}");

            // Define a mapping from known currency symbols to their localized equivalents.
            // This dictionary can be extended as needed.
            var currencyMap = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                { "$", GetLocalizedCurrencySymbol(CultureInfo.GetCultureInfo("en-US")) },   // US Dollar
                { "€", GetLocalizedCurrencySymbol(CultureInfo.GetCultureInfo("de-DE")) },   // Euro (German locale)
                { "£", GetLocalizedCurrencySymbol(CultureInfo.GetCultureInfo("en-GB")) },   // British Pound
                { "¥", GetLocalizedCurrencySymbol(CultureInfo.GetCultureInfo("ja-JP")) },   // Yen
                { "₹", GetLocalizedCurrencySymbol(CultureInfo.GetCultureInfo("hi-IN")) }    // Indian Rupee
            };

            // Replace any detected currency symbols with their localized equivalents.
            string localizedValue = formattedValue;
            foreach (var kvp in currencyMap)
            {
                if (localizedValue.Contains(kvp.Key))
                {
                    localizedValue = localizedValue.Replace(kvp.Key, kvp.Value);
                }
            }

            Console.WriteLine($"Localized value: {localizedValue}");

            // Optionally write the localized string back to another cell (e.g., B1) and save.
            const string outputCellAddress = "B1";
            Cell outputCell = worksheet.Cells[outputCellAddress];
            outputCell.PutValue(localizedValue);

            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with localized value at '{outputCellAddress}' to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Returns the currency symbol for the specified culture.
        /// </summary>
        /// <param name="culture">CultureInfo representing the target locale.</param>
        /// <returns>Currency symbol string.</returns>
        private static string GetLocalizedCurrencySymbol(CultureInfo culture)
        {
            // The NumberFormatInfo.CurrencySymbol provides the localized symbol.
            // If the culture does not define a currency symbol, fallback to the ISO currency code.
            try
            {
                return culture.NumberFormat.CurrencySymbol;
            }
            catch
            {
                // Fallback: use the three-letter ISO currency symbol derived from the region.
                try
                {
                    RegionInfo region = new RegionInfo(culture.Name);
                    return region.ISOCurrencySymbol;
                }
                catch
                {
                    // As a last resort, return an empty string.
                    return string.Empty;
                }
            }
        }
    }
}