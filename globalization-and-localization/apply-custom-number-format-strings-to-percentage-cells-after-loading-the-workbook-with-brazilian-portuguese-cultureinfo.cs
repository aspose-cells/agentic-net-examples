using System;
using System.Globalization;
using Aspose.Cells;

namespace ApplyCustomPercentageFormat
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Ensure that the input file exists at the specified location.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook from the input file.
                Workbook workbook = new Workbook(inputPath);

                // Set the workbook's culture to Brazilian Portuguese (pt-BR).
                // This influences number formatting, decimal separators, etc.
                workbook.Settings.CultureInfo = new CultureInfo("pt-BR");
                Console.WriteLine($"Workbook culture set to: {workbook.Settings.CultureInfo.Name}");

                // Define the custom number format for percentages.
                // The format string uses the culture's decimal separator automatically.
                // Example: 0,75 will be displayed as 75,00% in pt-BR.
                Style percentageStyle = workbook.CreateStyle();
                percentageStyle.Custom = "#,##0.00%";

                // Prepare a StyleFlag so that only the number format is applied
                // (other style attributes remain unchanged).
                StyleFlag flag = new StyleFlag
                {
                    NumberFormat = true
                };

                // Iterate through all worksheets and cells.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    // Determine the used range to avoid scanning empty cells.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            // Check if the cell already has a built‑in percentage format (index 10).
                            // Built‑in format indexes are documented by Excel; 10 corresponds to "0%".
                            Style currentStyle = cell.GetStyle();
                            if (currentStyle.Number == 10)
                            {
                                // Apply only the custom number format to this cell.
                                cell.SetStyle(percentageStyle, flag);
                                Console.WriteLine($"Applied custom percentage format to cell {cell.Name} on sheet \"{sheet.Name}\".");
                            }
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}