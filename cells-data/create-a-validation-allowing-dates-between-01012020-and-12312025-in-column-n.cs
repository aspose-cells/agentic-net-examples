using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the validation area: entire column N (zero‑based column index 13)
            // Here we limit the rows to 0‑1000 for demonstration; adjust as needed.
            CellArea validationArea = CellArea.CreateCellArea(0, 13, 1000, 13);

            // Access the validations collection and add a new validation for the area
            ValidationCollection validations = worksheet.Validations;
            int validationIndex = validations.Add(validationArea);
            Validation validation = validations[validationIndex];

            // Configure the validation to allow dates between 01/01/2020 and 12/31/2025
            validation.Type = ValidationType.Date;
            validation.Operator = OperatorType.Between;
            validation.Formula1 = "01/01/2020";
            validation.Formula2 = "12/31/2025";

            // Optional: provide user guidance and error messages
            validation.ShowInput = true;
            validation.InputTitle = "Date Required";
            validation.InputMessage = "Enter a date between 01/01/2020 and 12/31/2025.";
            validation.ShowError = true;
            validation.ErrorTitle = "Invalid Date";
            validation.ErrorMessage = "The date entered is outside the permitted range.";

            // Save the workbook
            string outputPath = "DateValidationDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}