using System;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

class LocalizeNumberFormats
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Load the workbook; create a new one if the input file does not exist
            Workbook workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();

            // Define the culture for localization (e.g., French - France)
            CultureInfo targetCulture = new CultureInfo("fr-FR");

            // Regular expression to match numeric patterns (integers, decimals, scientific notation)
            Regex numberRegex = new Regex(@"[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?", RegexOptions.Compiled);

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the used range of the worksheet
                Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;

                // Determine start and end indices
                int startRow = usedRange.FirstRow;
                int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
                int startCol = usedRange.FirstColumn;
                int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

                // Iterate through each cell in the used range
                for (int row = startRow; row <= endRow; row++)
                {
                    for (int col = startCol; col <= endCol; col++)
                    {
                        Cell cell = sheet.Cells[row, col];

                        // Retrieve the formatted text as displayed in Excel
                        string displayedText = cell.StringValue;

                        // Skip empty cells
                        if (string.IsNullOrEmpty(displayedText))
                            continue;

                        // Replace each numeric occurrence with its localized format
                        string localizedText = numberRegex.Replace(displayedText, match =>
                        {
                            if (double.TryParse(match.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double number))
                            {
                                return number.ToString(targetCulture);
                            }
                            return match.Value;
                        });

                        // Update cell if any changes were made
                        if (!localizedText.Equals(displayedText, StringComparison.Ordinal))
                        {
                            Style originalStyle = cell.GetStyle();
                            cell.PutValue(localizedText);
                            cell.SetStyle(originalStyle);
                        }
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}