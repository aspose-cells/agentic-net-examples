using System;
using Aspose.Cells;

namespace ApplyCustomNumberFormat
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some cells with values
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(5);
                sheet.Cells["A3"].PutValue(20);
                sheet.Cells["A4"].PutValue(30);

                // Add formulas – some will evaluate to negative numbers
                sheet.Cells["B1"].Formula = "A1-A2"; // 5  (positive)
                sheet.Cells["B2"].Formula = "A2-A1"; // -5 (negative)
                sheet.Cells["B3"].Formula = "A3-A4"; // -10 (negative)
                sheet.Cells["B4"].Formula = "A4-A3"; // 10 (positive)

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Define the custom number format (positive;negative)
                // Positive numbers: normal, Negative numbers: red with minus sign
                string customNumberFormat = "#,##0.00;[Red]-#,##0.00";

                // Create a style that contains only the custom number format
                Style negativeStyle = workbook.CreateStyle();
                negativeStyle.Custom = customNumberFormat;

                // Use StyleFlag to apply only the NumberFormat part of the style
                StyleFlag numberFormatFlag = new StyleFlag();
                numberFormatFlag.NumberFormat = true;

                // Iterate through all cells that contain formulas
                // and apply the custom format only when the evaluated result is negative
                Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;
                foreach (Cell cell in usedRange)
                {
                    // Check if the cell contains a formula and holds a numeric result
                    if (cell.IsFormula && cell.Type == CellValueType.IsNumeric)
                    {
                        double value = cell.DoubleValue;
                        if (value < 0)
                        {
                            // Apply only the number format to this cell
                            cell.SetStyle(negativeStyle, numberFormatFlag);
                        }
                    }
                }

                // Save the workbook to a file
                string outputPath = "FormattedNegatives.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Cells with negative formula results now display using the custom number format.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}