using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook();
                workbook.Worksheets[0].Name = "Sheet1";
            }

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // Define the range for column G (zero‑based index 6).
            CellArea area = new CellArea
            {
                StartRow = 0,
                EndRow = sheet.Cells.MaxDataRow,
                StartColumn = 6,
                EndColumn = 6
            };

            // Add integer (whole number) validation that restricts values between 10 and 500.
            int validationIndex = sheet.Validations.Add(area);
            Validation validation = sheet.Validations[validationIndex];
            validation.Type = ValidationType.WholeNumber;
            validation.Operator = OperatorType.Between;
            validation.Formula1 = "10";
            validation.Formula2 = "500";

            // Optional UI messages.
            validation.ShowError = true;
            validation.ErrorTitle = "Invalid Input";
            validation.ErrorMessage = "Please enter an integer between 10 and 500.";
            validation.ShowInput = true;
            validation.InputTitle = "Enter Value";
            validation.InputMessage = "Enter an integer between 10 and 500.";

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}