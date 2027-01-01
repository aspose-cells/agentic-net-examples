using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsDataValidationAccent5
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ValidationAccent5.xlsx";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data (optional)
                for (int row = 0; row < 10; row++)
                {
                    sheet.Cells[row, 0].PutValue($"Item {row + 1}");
                }

                // Define the range where the validation will be applied (A2:A11)
                // Rows are zero‑based, so row 1 corresponds to Excel row 2
                int firstRow = 1;
                int lastRow = 10;
                int firstColumn = 0; // Column A
                int lastColumn = 0;  // Column A

                // Create a CellArea for the target range
                CellArea area = new CellArea
                {
                    StartRow = firstRow,
                    StartColumn = firstColumn,
                    EndRow = lastRow,
                    EndColumn = lastColumn
                };

                // Add a data validation for the specified area
                int validationIndex = sheet.Validations.Add(area);
                Validation validation = sheet.Validations[validationIndex];

                // Set validation type to WholeNumber and operator to Between
                validation.Type = ValidationType.WholeNumber;
                validation.Operator = OperatorType.Between;
                validation.Formula1 = "1";
                validation.Formula2 = "100";

                // Show input message when the cell is selected
                validation.ShowInput = true;
                validation.InputTitle = "Enter Number";
                validation.InputMessage = "Please enter an integer between 1 and 100.";

                // Attempt to retrieve the workbook theme's Accent5 color (if supported)
                Color accent5 = Color.Empty;
                try
                {
                    // The Theme property may return a Theme object with Accent5 in newer versions.
                    var theme = workbook.Theme; // May be a Theme object or null
                    var accentProp = theme?.GetType().GetProperty("Accent5");
                    if (accentProp != null)
                    {
                        var value = accentProp.GetValue(theme);
                        if (value is Color c)
                            accent5 = c;
                    }
                }
                catch
                {
                    // Ignore – accent5 will remain empty.
                }

                if (!accent5.IsEmpty)
                {
                    // Future: apply accent5 to validation UI if API becomes available.
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                if (!accent5.IsEmpty)
                {
                    Console.WriteLine($"Theme Accent5 color retrieved (ARGB: {accent5.ToArgb():X8}).");
                }
                else
                {
                    Console.WriteLine("Theme Accent5 color could not be retrieved with the current API version.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}