using System;
using Aspose.Cells;

namespace CellAreaWholeNumberValidation
{
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the cell area covering rows 2‑100 in column A (zero‑based indices)
            // Row 2 -> index 1, Row 100 -> index 99, Column A -> index 0
            CellArea validationArea = CellArea.CreateCellArea(startRow: 1, startColumn: 0, endRow: 99, endColumn: 0);

            // Access the validations collection of the worksheet
            ValidationCollection validations = worksheet.Validations;

            // Add a new validation for the defined area
            int validationIndex = validations.Add(validationArea);
            Validation validation = validations[validationIndex];

            // Configure the validation as a whole‑number between 1 and 1000
            validation.Type = ValidationType.WholeNumber;
            validation.Operator = OperatorType.Between;
            validation.Formula1 = "1";      // Minimum allowed value
            validation.Formula2 = "1000";   // Maximum allowed value

            // Optional: set user‑visible messages
            validation.InputTitle = "Enter Whole Number";
            validation.InputMessage = "Please enter a whole number between 1 and 1000.";
            validation.ErrorTitle = "Invalid Input";
            validation.ErrorMessage = "The value must be a whole number within the specified range.";
            validation.ShowInput = true;
            validation.ShowError = true;

            // Save the workbook to a file
            string outputPath = "WholeNumberValidation.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}