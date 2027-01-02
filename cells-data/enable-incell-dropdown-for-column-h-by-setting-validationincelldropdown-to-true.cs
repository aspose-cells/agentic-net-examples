using System;
using Aspose.Cells;

namespace EnableInCellDropdown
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

                // Define the range for column H (index 7). Here we apply to rows 1 through 1000.
                // Adjust the row count as needed.
                int startRow = 0;          // Row 1 (zero‑based)
                int endRow = 999;          // Row 1000
                int columnIndex = 7;       // Column H (A=0, B=1, ..., H=7)

                // Create a CellArea that covers the desired range in column H
                CellArea area = new CellArea
                {
                    StartRow = startRow,
                    EndRow = endRow,
                    StartColumn = columnIndex,
                    EndColumn = columnIndex
                };

                // Add a new validation to the worksheet's ValidationCollection
                ValidationCollection validations = worksheet.Validations;
                int validationIndex = validations.Add(area);
                Validation validation = validations[validationIndex];

                // Set the validation type to List and provide the list of acceptable values
                validation.Type = ValidationType.List;
                // Example list – you can replace with any comma‑separated values
                validation.Formula1 = "Option1,Option2,Option3,Option4";

                // Enable the in‑cell dropdown list
                validation.InCellDropDown = true;

                // Optional: set a friendly input message
                validation.ShowInput = true;
                validation.InputTitle = "Select an option";
                validation.InputMessage = "Please choose a value from the dropdown.";

                // Save the workbook to a file
                string outputPath = "ColumnH_InCellDropdown.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("In‑cell dropdown enabled for column H.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}