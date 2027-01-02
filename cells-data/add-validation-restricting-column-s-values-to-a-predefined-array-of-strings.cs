using System;
using Aspose.Cells;

namespace ColumnSValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Optional: add a header for column S
                worksheet.Cells["S1"].PutValue("Category");

                // Define the list of allowed values for column S
                string[] allowedValues = new string[] { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                // Build a comma‑separated string as required by the List validation type
                string listFormula = string.Join(",", allowedValues);

                // Define the area to which the validation will be applied.
                // Here we apply it to rows 2 through 100 in column S (zero‑based column index 18)
                int startRow = 1;   // Row 2 (zero‑based)
                int endRow = 99;    // Row 100
                int columnIndex = 18; // Column S
                CellArea validationArea = CellArea.CreateCellArea(startRow, columnIndex, endRow, columnIndex);

                // Access the worksheet's validation collection and add a new validation
                ValidationCollection validations = worksheet.Validations;
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // Configure the validation as a List type
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true;          // Show dropdown arrow
                validation.Formula1 = listFormula;         // Set the allowed list

                // Optional: customize messages shown to the user
                validation.ShowInput = true;
                validation.InputTitle = "Select Category";
                validation.InputMessage = $"Please select one of the following: {listFormula}";
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid Entry";
                validation.ErrorMessage = "The value entered is not in the allowed list.";

                // Save the workbook to a file
                string outputPath = "ColumnSValidation.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Column S (rows 2‑{endRow + 1}) now restricts entries to: {listFormula}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the validation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}