using System;
using Aspose.Cells;

namespace AsposeCellsDataValidationExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // ------------------------------------------------------------
                // 1. Create a hidden worksheet that will hold the allowed list
                // ------------------------------------------------------------
                // Add a new worksheet (it will be the second sheet, index 1)
                int hiddenSheetIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenSheetIndex];
                hiddenSheet.Name = "AllowedValues";

                // Populate the hidden sheet with the list items (A1:A5)
                string[] allowedItems = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                for (int i = 0; i < allowedItems.Length; i++)
                {
                    hiddenSheet.Cells[i, 0].PutValue(allowedItems[i]); // Column A (index 0)
                }

                // Hide the worksheet from the UI
                // Setting IsVisible to false hides the sheet; alternatively, IsVeryHidden can be used in GridDesktop.
                hiddenSheet.IsVisible = false;

                // ------------------------------------------------------------
                // 2. Create a visible worksheet where the validation will be applied
                // ------------------------------------------------------------
                Worksheet mainSheet = workbook.Worksheets[0];
                mainSheet.Name = "DataEntry";

                // Define the cell (e.g., B2) where the drop‑down list will appear
                int targetRow = 1;    // Row index 1 => B2
                int targetColumn = 1; // Column index 1 => B2

                // ------------------------------------------------------------
                // 3. Add a data validation of type List that references the hidden range
                // ------------------------------------------------------------
                // Create a CellArea that covers the target cell
                CellArea validationArea = CellArea.CreateCellArea(targetRow, targetColumn, targetRow, targetColumn);

                // Access the validations collection of the main sheet
                ValidationCollection validations = mainSheet.Validations;

                // Add a new validation and obtain its index
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // Configure the validation
                validation.Type = ValidationType.List;               // List validation
                validation.InCellDropDown = true;                    // Show the drop‑down arrow
                validation.IgnoreBlank = true;                       // Optional: allow blanks
                validation.ShowInput = true;                         // Optional: show input message
                validation.ShowError = true;                         // Optional: show error dialog

                // Build the formula that points to the hidden range.
                // Note: Sheet names that contain spaces must be enclosed in single quotes.
                string hiddenRangeFormula = $"'{hiddenSheet.Name}'!A1:A{allowedItems.Length}";
                validation.Formula1 = hiddenRangeFormula;

                // Optional: set user‑friendly messages
                validation.InputTitle = "Select a fruit";
                validation.InputMessage = "Choose a fruit from the list.";
                validation.ErrorTitle = "Invalid selection";
                validation.ErrorMessage = "Please select a value from the provided list.";

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "DataValidationWithHiddenList.xlsx";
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
}