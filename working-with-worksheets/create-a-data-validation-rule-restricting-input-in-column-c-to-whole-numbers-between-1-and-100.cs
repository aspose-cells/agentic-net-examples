using System;
using Aspose.Cells;

namespace AsposeCellsDataValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the validation area: entire column C (zero‑based column index 2)
                // From row 0 to the maximum row supported by the format (1,048,575 for XLSX)
                int startRow = 0;
                int endRow = worksheet.Cells.MaxDataRow; // will be -1 for an empty sheet, so we use the maximum possible row
                if (endRow < 0) endRow = 1048575; // XLSX maximum row index
                int columnIndex = 2; // Column C

                CellArea validationArea = CellArea.CreateCellArea(startRow, columnIndex, endRow, columnIndex);

                // Get the validations collection of the worksheet
                ValidationCollection validations = worksheet.Validations;

                // Add a new validation for the defined area
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // Configure the validation: whole numbers between 1 and 100
                validation.Type = ValidationType.WholeNumber;
                validation.Operator = OperatorType.Between;
                validation.Formula1 = "1";
                validation.Formula2 = "100";

                // Optional: provide user-friendly messages
                validation.ShowInput = true;
                validation.InputTitle = "Enter a Number";
                validation.InputMessage = "Please enter a whole number between 1 and 100.";
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid Entry";
                validation.ErrorMessage = "The value must be a whole number between 1 and 100.";

                // Save the workbook to a file
                string outputPath = "ColumnC_WholeNumber_1_100.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the data validation:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}