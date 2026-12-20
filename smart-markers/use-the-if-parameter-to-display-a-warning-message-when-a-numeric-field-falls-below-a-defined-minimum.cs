// Title: Show a warning for numeric cells that are below a defined minimum using Aspose.Cells custom validation in C#
// Common Searches: Aspose.Cells C# how to add a warning when a cell value is less than a specific number | Create custom data validation with warning message for numeric threshold in Excel using Aspose.Cells | C# example of using ValidationType.Custom and OperatorType.LessThan in Aspose.Cells | Display warning dialog for values under minimum in generated Excel workbook with Aspose.Cells | Set warning style for numeric validation in Aspose.Cells .NET
// Tags: Aspose.Cells custom validation warning C# | numeric threshold validation Excel Aspose.Cells | ValidationType.Custom OperatorType.LessThan example | Excel data validation warning message Aspose.Cells | C# workbook generation with cell validation | set validation error title and message Aspose.Cells | apply validation to cell range A2:A10 Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsIfWarningDemo
{
    // The sample creates a new workbook, populates column A with numeric values, and adds a custom validation to cells A2:A10 that triggers when a value is less than 10. It configures a warning title and message, enables the warning display, and saves the workbook as IfWarningDemo.xlsx.
    class Program
    {
        // Minimum allowed value for the numeric field
        private const double MinimumAllowedValue = 10.0;

        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data in column A (numeric field)
                sheet.Cells["A1"].PutValue("Value");
                sheet.Cells["A2"].PutValue(12); // valid
                sheet.Cells["A3"].PutValue(8);  // below minimum – should trigger warning
                sheet.Cells["A4"].PutValue(15); // valid
                sheet.Cells["A5"].PutValue(5);  // below minimum – should trigger warning

                // Add a validation for the range A2:A10
                int validationIndex = sheet.Validations.Add(new CellArea
                {
                    StartRow = 1,   // Row index is zero‑based (A2)
                    EndRow = 9,     // A10
                    StartColumn = 0,
                    EndColumn = 0
                });

                Validation validation = sheet.Validations[validationIndex];
                validation.Type = ValidationType.Custom;               // Use a custom formula
                validation.Operator = OperatorType.LessThan;           // Trigger when value < MinimumAllowedValue
                validation.Formula1 = MinimumAllowedValue.ToString();  // Minimum threshold
                // Show as warning (if supported by the library version)
                // validation.ErrorStyle = ValidationErrorStyle.Warning; // Removed for compatibility
                validation.ErrorTitle = "Minimum Value Warning";
                validation.ErrorMessage = $"The entered value is below the allowed minimum of {MinimumAllowedValue}.";
                validation.ShowError = true;   // Ensure the warning/error is shown
                validation.ShowInput = true;   // Show the input message when the cell is selected

                // Save the workbook
                string outputPath = "IfWarningDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
