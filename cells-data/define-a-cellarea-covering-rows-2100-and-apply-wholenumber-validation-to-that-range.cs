// Title: Add whole-number data validation (1‑1000) to rows 2‑100, columns A‑J using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to apply whole number validation to a specific cell range | Create CellArea for rows 2 to 100 and set numeric validation in .NET | Set Excel data validation between 1 and 1000 for columns A to J with Aspose.Cells | Add validation to worksheet using ValidationCollection for whole numbers in C#
// Tags: Aspose.Cells numeric validation C# | CellArea definition for validation Aspose | worksheet ValidationCollection usage | Excel data validation Xlsx .NET | apply whole number rule rows 2-100 Aspose

using System;
using Aspose.Cells;

namespace WholeNumberValidationDemo
{
    // The example creates a new workbook, defines a CellArea covering rows 2‑100 and columns A‑J, adds a whole‑number validation (values 1‑1000) to that area via the worksheet's ValidationCollection, configures input and error messages, and saves the file as WholeNumberValidation.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the cell area: rows 2‑100 (zero‑based indices 1‑99), columns A‑J (0‑9)
            // Adjust column range as needed; here we use A‑J for demonstration.
            CellArea validationArea = CellArea.CreateCellArea(1, 0, 99, 9);

            // Access the validations collection of the worksheet
            ValidationCollection validations = worksheet.Validations;

            // Add a new validation for the defined area
            int validationIndex = validations.Add(validationArea);
            Validation validation = validations[validationIndex];

            // Configure the validation as Whole Number between 1 and 1000
            validation.Type = ValidationType.WholeNumber;
            validation.Operator = OperatorType.Between;
            validation.Formula1 = "1";
            validation.Formula2 = "1000";

            // Optional: set user messages
            validation.InputTitle = "Enter Whole Number";
            validation.InputMessage = "Please enter a whole number between 1 and 1000.";
            validation.ErrorTitle = "Invalid Input";
            validation.ErrorMessage = "The value must be a whole number within the specified range.";
            validation.ShowInput = true;
            validation.ShowError = true;

            // Save the workbook
            string outputPath = "WholeNumberValidation.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'. Whole‑number validation applied to rows 2‑100, columns A‑J.");
        }
    }
}
