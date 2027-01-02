using System;
using Aspose.Cells;

namespace AsposeCellsValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "TimeValidationColumnT.xlsx";

            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the validation area: entire column T (index 19)
                // Excel supports rows 0‑1048575 (0‑based indexing)
                const int startRow = 0;
                const int endRow = 1048575; // maximum row index in Excel
                const int columnT = 19;     // column T (A=0, B=1, ..., T=19)

                CellArea validationArea = CellArea.CreateCellArea(startRow, columnT, endRow, columnT);

                // Access the validations collection of the worksheet
                ValidationCollection validations = worksheet.Validations;

                // Add a new validation for the defined area
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // Set validation type to Time
                validation.Type = ValidationType.Time;

                // Set operator to Between (value must be between two times)
                validation.Operator = OperatorType.Between;

                // Set the lower and upper bounds (09:00 and 17:00)
                // Times are expressed as strings in HH:MM format
                validation.Formula1 = "\"09:00\"";
                validation.Formula2 = "\"17:00\"";

                // Optional: configure messages shown to the user
                validation.InputTitle = "Allowed Time";
                validation.InputMessage = "Enter a time between 09:00 and 17:00.";
                validation.ErrorTitle = "Invalid Time";
                validation.ErrorMessage = "The time must be between 09:00 and 17:00.";
                validation.ShowInput = true;
                validation.ShowError = true;

                // Optional: disable the in‑cell dropdown (not needed for time validation)
                validation.InCellDropDown = false;

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Time validation applied to column T (09:00‑17:00).");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the validation:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}