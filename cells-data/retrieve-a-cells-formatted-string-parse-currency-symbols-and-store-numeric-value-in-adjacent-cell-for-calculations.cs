// Title: Read formatted currency text from an Excel cell and write the numeric value to the next column using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get displayed cell value with currency formatting | how to strip currency symbols from Excel cell text using Aspose.Cells | parse formatted currency string to double in .NET with Aspose.Cells | write numeric result to adjacent column in an Excel workbook using Aspose.Cells | convert Excel formatted currency to plain number for calculations with Aspose.Cells | C# extract visible text from Excel cell and store numeric value in next column
// Tags: extract displayed cell text Aspose.Cells | remove currency symbols regex C# | parse cleaned string to double C# | write value to neighboring column Aspose.Cells | set two decimal number format Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace CurrencyParsingExample
{
    // The example loads an input.xlsx workbook, iterates over each used row in the first worksheet, retrieves the displayed (formatted) string of the cell in column A, removes currency symbols and grouping characters with a regular expression, parses the cleaned text to a double using invariant and current cultures, writes the numeric value to column B, applies a two‑decimal‑place number format, and saves the result as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Column indexes (0‑based): A = source, B = target
            const int sourceColumn = 0;
            const int targetColumn = 1;

            // Determine the last used row
            int maxRow = cells.MaxDataRow;

            // Regex to keep digits, decimal separator, minus sign, and dot/comma
            Regex cleanNumberRegex = new Regex(@"[^\d\.,\-]", RegexOptions.Compiled);

            // Process each row with data in the source column
            for (int row = 0; row <= maxRow; row++)
            {
                try
                {
                    Cell sourceCell = cells[row, sourceColumn];

                    // Skip if the cell is null or empty
                    if (sourceCell == null || sourceCell.Type == CellValueType.IsNull)
                        continue;

                    // Get the displayed (formatted) string value
                    string displayedText = sourceCell.GetStringValue(CellValueFormatStrategy.DisplayString);

                    if (string.IsNullOrWhiteSpace(displayedText))
                        continue;

                    // Remove currency symbols and grouping separators
                    string cleaned = cleanNumberRegex.Replace(displayedText, string.Empty);

                    // Try parsing with invariant culture first
                    double numericValue;
                    bool parsed = double.TryParse(
                        cleaned,
                        NumberStyles.Any,
                        CultureInfo.InvariantCulture,
                        out numericValue);

                    // If that fails, try the current culture
                    if (!parsed)
                    {
                        parsed = double.TryParse(
                            cleaned,
                            NumberStyles.Any,
                            CultureInfo.CurrentCulture,
                            out numericValue);
                    }

                    if (!parsed)
                    {
                        Console.WriteLine($"Row {row + 1}: Unable to parse \"{displayedText}\".");
                        continue;
                    }

                    // Write the numeric value to the adjacent cell
                    Cell targetCell = cells[row, targetColumn];
                    targetCell.PutValue(numericValue);

                    // Apply a standard number format (two decimal places)
                    Style style = targetCell.GetStyle();
                    style.Number = 2; // 2 = Number with two decimal places
                    targetCell.SetStyle(style);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing row {row + 1}: {ex.Message}");
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
