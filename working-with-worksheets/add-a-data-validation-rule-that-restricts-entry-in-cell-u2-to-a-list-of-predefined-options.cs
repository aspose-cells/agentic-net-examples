using System;
using Aspose.Cells;

namespace DataValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (or load an existing one if needed)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the cell address for U2 (column index 20, row index 1)
                const int targetRow = 1;      // Row 2 (zero‑based)
                const int targetColumn = 20;  // Column U (zero‑based)

                // Retrieve the Validation object for the target cell
                Validation validation = worksheet.Cells[targetRow, targetColumn].GetValidation();

                // Set the validation type to List
                validation.Type = ValidationType.List;

                // Define the list of allowed options (comma‑separated, enclosed in double quotes)
                // Example options: "Red", "Green", "Blue"
                validation.Formula1 = "\"Red,Green,Blue\"";

                // Enable the in‑cell drop‑down list
                validation.InCellDropDown = true;

                // Optional: set input and error messages for better UX
                validation.ShowInput = true;
                validation.InputTitle = "Select a Color";
                validation.InputMessage = "Please choose one of the predefined colors.";
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid Selection";
                validation.ErrorMessage = "The value entered is not in the allowed list.";

                // Save the workbook to a file
                string outputPath = "DataValidationDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Cell U2 now has a list validation with options: Red, Green, Blue.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred while creating the data validation:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}