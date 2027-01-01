using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the cell area that covers the entire column E (zero‑based index 4)
            // Excel has 1,048,576 rows (0‑based index 0..1,048,575)
            CellArea columnEArea = new CellArea
            {
                StartRow = 0,
                StartColumn = 4, // Column E
                EndRow = 1048575,
                EndColumn = 4
            };

            // Add a new validation rule to the worksheet
            ValidationCollection validations = worksheet.Validations;
            int validationIndex = validations.Add(columnEArea);
            Validation validation = validations[validationIndex];

            // Configure the validation to allow only dates between Jan 1 and Dec 31, 2023
            validation.Type = ValidationType.Date;
            validation.Operator = OperatorType.Between;
            // Formula1 and Formula2 accept date strings in a locale‑independent format
            validation.Formula1 = "1/1/2023";
            validation.Formula2 = "12/31/2023";

            // Optional: user‑friendly messages
            validation.InputTitle = "Enter a Date";
            validation.InputMessage = "Please enter a date between Jan 1 2023 and Dec 31 2023.";
            validation.ErrorTitle = "Invalid Date";
            validation.ErrorMessage = "The date must be within the range Jan 1 2023 – Dec 31 2023.";
            validation.ShowInput = true;
            validation.ShowError = true;

            // Save the workbook
            string outputPath = "DateValidationColumnE.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}