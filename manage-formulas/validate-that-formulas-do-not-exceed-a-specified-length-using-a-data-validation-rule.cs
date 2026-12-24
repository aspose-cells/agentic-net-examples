using System;
using Aspose.Cells;

namespace FormulaLengthValidationDemo
{
    class Program
    {
        /// <summary>
        /// The maximum allowed length for a formula (in characters).
        /// Adjust this value as needed.
        /// </summary>
        private const int MaxFormulaLength = 30;

        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the range where the validation will be applied (A1:A10)
                CellArea validationArea = CellArea.CreateCellArea(0, 0, 9, 0); // rows 0‑9, column 0 (A)

                // Access the validations collection of the worksheet
                ValidationCollection validations = worksheet.Validations;

                // Add a new validation for the defined area
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // Configure the validation as a custom rule that checks formula length
                // The FORMULATEXT function returns the formula as a string.
                // LEN calculates its length. The rule ensures it does not exceed MaxFormulaLength.
                validation.Type = ValidationType.Custom;
                // Use the correct enum for alert style
                validation.AlertStyle = ValidationAlertType.Stop;
                validation.ErrorTitle = "Formula Too Long";
                validation.ErrorMessage = $"The formula entered exceeds the allowed length of {MaxFormulaLength} characters.";
                validation.ShowError = true;

                // Build the custom formula. Using relative A1 reference (A1) so Excel adjusts it per cell.
                // Example: =LEN(FORMULATEXT(A1))<=30
                string customFormula = $"=LEN(FORMULATEXT(A1))<={MaxFormulaLength}";
                // Set the formula for the validation. The formula is not R1C1 and not locale‑specific.
                validation.SetFormula1(customFormula, isR1C1: false, isLocal: false);

                // OPTIONAL: Demonstrate the validation by inserting a short and a long formula.
                // Short formula (within limit)
                worksheet.Cells["A1"].Formula = "=SUM(B1:B5)"; // length 12
                // Long formula (exceeds limit)
                worksheet.Cells["A2"].Formula = "=IF(AND(SUM(B1:B5)>100,AVERAGE(C1:C5)<50),\"OK\",\"TooLongFormulaExample\")";

                // Save the workbook
                string outputPath = "FormulaLengthValidationDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Data validation rule applied to range A1:A10:");
                Console.WriteLine($"  - Custom formula: {customFormula}");
                Console.WriteLine($"  - Maximum allowed formula length: {MaxFormulaLength} characters");
                Console.WriteLine("Try opening the file in Excel and entering a formula longer than the limit to see the validation in action.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}