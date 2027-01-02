using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace NumericStringConversionDemo
{
    class Program
    {
        /// <summary>
        /// Converts numeric strings in the specified range of a worksheet to actual numeric values
        /// using the provided culture's decimal separator.
        /// </summary>
        /// <param name="worksheet">Target worksheet.</param>
        /// <param name="rangeAddress">A1‑style address of the range (e.g., "A1:A10").</param>
        /// <param name="culture">CultureInfo that defines the decimal separator.</param>
        private static void ConvertNumericStringsInRange(Worksheet worksheet, string rangeAddress, CultureInfo culture)
        {
            try
            {
                // Create a Range object for the address (fully qualified to avoid ambiguity with System.Range).
                Aspose.Cells.Range range = worksheet.Cells.CreateRange(rangeAddress);

                // Iterate through each cell in the range.
                foreach (Cell cell in range)
                {
                    // Only process cells that currently hold a string value.
                    if (cell.Type == CellValueType.IsString && cell.Value != null)
                    {
                        string rawText = cell.StringValue.Trim();

                        // Try to parse the string using the supplied culture.
                        if (double.TryParse(rawText, NumberStyles.Any, culture, out double numericValue))
                        {
                            // Replace the string with the numeric value.
                            cell.PutValue(numericValue);

                            // Apply a simple number format that matches the culture.
                            Style style = cell.GetStyle();
                            style.Custom = culture.NumberFormat.NumberDecimalSeparator == "," ? "#,##0.00" : "0.00";
                            cell.SetStyle(style);
                        }
                        else
                        {
                            // If parsing fails, report it.
                            Console.WriteLine($"Unable to parse \"{rawText}\" in cell {cell.Name} using culture {culture.Name}.");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error converting numeric strings in range {rangeAddress}: {ex.Message}");
            }
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample numeric strings.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data: mix of US and German formatted numbers.
                string[] sampleValues = new string[]
                {
                    "1234.56",   // US format (dot as decimal)
                    "1,234.56",  // US format with thousand separator
                    "1234,56",   // German format (comma as decimal)
                    "1.234,56",  // German format with thousand separator
                    "12 345,67", // German format with space as thousand separator
                    "NotANumber" // Non‑numeric string
                };

                // Write the sample strings into column A (A1:A6).
                for (int i = 0; i < sampleValues.Length; i++)
                {
                    sheet.Cells[i, 0].PutValue(sampleValues[i]);
                }

                // Save the original workbook for reference.
                string originalPath = "OriginalData.xlsx";
                workbook.Save(originalPath);
                Console.WriteLine($"Saved original data to {originalPath}");

                // -----------------------------------------------------------------
                // 2. Convert the strings using a specific culture.
                // -----------------------------------------------------------------
                // Example: German culture (de-DE) uses ',' as decimal separator.
                CultureInfo germanCulture = new CultureInfo("de-DE");

                // Convert the range A1:A6.
                ConvertNumericStringsInRange(sheet, "A1:A6", germanCulture);

                // -----------------------------------------------------------------
                // 3. Save the result.
                // -----------------------------------------------------------------
                string convertedPath = "ConvertedData.xlsx";
                workbook.Save(convertedPath);
                Console.WriteLine($"Conversion completed. Files saved:");
                Console.WriteLine($" - {originalPath}");
                Console.WriteLine($" - {convertedPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}