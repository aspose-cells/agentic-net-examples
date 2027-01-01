using System;
using Aspose.Cells;

namespace DropDownDemo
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

                // -------------------------------------------------
                // 1. Create a lookup table (e.g., in column A rows 1‑5)
                // -------------------------------------------------
                string[] lookupValues = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                for (int i = 0; i < lookupValues.Length; i++)
                {
                    // Cells are zero‑based; A1 is (0,0)
                    worksheet.Cells[i, 0].PutValue(lookupValues[i]);
                }

                // -------------------------------------------------
                // 2. Add a drop‑down list to cell O1 (column 14, row 0)
                // -------------------------------------------------
                // Define the cell area for O1
                CellArea targetArea = CellArea.CreateCellArea(0, 14, 0, 14); // O1

                // Access the validations collection and add a new validation for O1
                ValidationCollection validations = worksheet.Validations;
                int validationIndex = validations.Add(targetArea);
                Validation validation = validations[validationIndex];

                // Configure the validation as a List type that points to the lookup range
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true;               // Show the drop‑down arrow
                validation.ShowInput = true;                    // Show input message when cell is selected
                validation.ShowError = true;                    // Show error dialog on invalid entry
                validation.InputTitle = "Select a fruit";
                validation.InputMessage = "Please choose a fruit from the list.";
                validation.ErrorTitle = "Invalid selection";
                validation.ErrorMessage = "The value you entered is not in the list.";

                // Formula1 must be a string that represents the range containing the list values.
                // Using absolute references ensures the range stays correct even if the sheet is moved.
                validation.Formula1 = "=A1:A5";

                // -------------------------------------------------
                // 3. Save the workbook
                // -------------------------------------------------
                string outputPath = "DropDownDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Cell O1 now contains a drop‑down list referencing the lookup table in A1:A5.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the drop‑down list:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}