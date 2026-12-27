using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeWithValidationDemo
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
                worksheet.Name = "Demo";

                // ------------------------------------------------------------
                // 1. Prepare a range that will be used for validation and for the combo box list
                // ------------------------------------------------------------
                // Fill some sample data that will be used as a list for the combo box
                worksheet.Cells["A2"].PutValue("Low");
                worksheet.Cells["A3"].PutValue("Medium");
                worksheet.Cells["A4"].PutValue("High");

                // ------------------------------------------------------------
                // 2. Add a data validation rule to restrict numeric input (1 – 100) in cell B2
                // ------------------------------------------------------------
                // Define the cell area for the validation (B2)
                CellArea numericArea = new CellArea
                {
                    StartRow = 1,    // Row index is zero‑based (B2 -> row 1)
                    EndRow = 1,
                    StartColumn = 1, // Column B -> index 1
                    EndColumn = 1
                };

                // Add the validation using the recommended overload
                int validationIndex = worksheet.Validations.Add(numericArea);
                Validation numericValidation = worksheet.Validations[validationIndex];

                // Configure the validation (whole numbers between 1 and 100)
                numericValidation.Type = ValidationType.WholeNumber;
                numericValidation.Operator = OperatorType.Between;
                numericValidation.Formula1 = "1";
                numericValidation.Formula2 = "100";
                numericValidation.ShowError = true;
                numericValidation.ErrorTitle = "Invalid Input";
                numericValidation.ErrorMessage = "Please enter a whole number between 1 and 100.";

                // ------------------------------------------------------------
                // 3. Add a ComboBox shape that is linked to cell B2 and uses the list in column A
                // ------------------------------------------------------------
                // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                ComboBox comboBox = worksheet.Shapes.AddComboBox(1, 0, 1, 0, 120, 20);
                comboBox.Name = "InputComboBox";

                // Link the combo box to the cell that has the numeric validation (B2)
                comboBox.LinkedCell = "B2";

                // Set the list source to the range A2:A4 (the textual options)
                comboBox.InputRange = "A2:A4";

                // Optional: set how many items are visible when the drop‑down is opened
                comboBox.DropDownLines = 3;

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "ShapeWithValidation.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}