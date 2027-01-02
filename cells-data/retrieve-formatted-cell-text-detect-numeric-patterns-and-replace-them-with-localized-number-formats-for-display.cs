using System;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsNumberFormatDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input CSV file path (ensure the file exists in the working directory)
            string inputCsvPath = "input.csv";
            // Output Excel file path
            string outputExcelPath = "output.xlsx";

            if (!File.Exists(inputCsvPath))
            {
                Console.WriteLine($"Error: Input file \"{inputCsvPath}\" not found.");
                return;
            }

            try
            {
                // Load the CSV file into a workbook. Aspose.Cells automatically detects CSV format.
                Workbook workbook = new Workbook(inputCsvPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Regular expression to detect numeric patterns (integers or decimals, optional sign)
                Regex numericRegex = new Regex(@"^[\s]*[+-]?(\d{1,3}(,\d{3})*|\d+)(\.\d+)?[\s]*$", RegexOptions.Compiled);

                // Iterate through all used cells
                for (int row = 0; row <= worksheet.Cells.MaxDataRow; row++)
                {
                    for (int col = 0; col <= worksheet.Cells.MaxDataColumn; col++)
                    {
                        Cell cell = worksheet.Cells[row, col];
                        string cellText = cell.StringValue; // Retrieves the formatted text of the cell

                        if (string.IsNullOrWhiteSpace(cellText))
                            continue;

                        // Check if the cell text matches a numeric pattern
                        if (numericRegex.IsMatch(cellText))
                        {
                            // Try to parse the numeric value using invariant culture (ignores locale-specific separators)
                            if (double.TryParse(cellText, NumberStyles.Any, CultureInfo.InvariantCulture, out double numericValue))
                            {
                                // Replace the cell value with the numeric value (ensures the cell is of numeric type)
                                cell.PutValue(numericValue);

                                // Create a new style that contains only the number format change
                                Style numberStyle = workbook.CreateStyle();
                                // Example: localized format for United Kingdom (comma as thousand separator, dot as decimal)
                                // You can change the culture identifier to any locale you need, e.g., "en-US", "de-DE", etc.
                                CultureInfo targetCulture = new CultureInfo("en-GB");
                                // Build a custom number format string that respects the target culture
                                // The format "#,##0.00" will automatically use the culture's separators when applied.
                                numberStyle.Custom = "#,##0.00";

                                // Apply only the number format part of the style using StyleFlag
                                StyleFlag flag = new StyleFlag();
                                flag.NumberFormat = true;

                                // Apply the style to the current cell
                                cell.SetStyle(numberStyle, flag);
                            }
                            else
                            {
                                // If parsing fails, write a warning but continue processing other cells
                                Console.WriteLine($"Warning: Unable to parse numeric value in cell {cell.Name} with text \"{cellText}\".");
                            }
                        }
                    }
                }

                // Save the modified workbook to the desired output format
                workbook.Save(outputExcelPath);
                Console.WriteLine($"Processing complete. Output saved to \"{outputExcelPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}