using System;
using System.IO;
using Aspose.Cells;

namespace DynamicValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file
            const string outputPath = "DynamicValidationDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Define the initial validation range (A2:A5) – rows 1‑4 (0‑based)
                // ------------------------------------------------------------
                CellArea initialArea = CellArea.CreateCellArea(startRow: 1, startColumn: 0, endRow: 4, endColumn: 0);

                // Add a list validation that allows only "Red", "Green", "Blue"
                ValidationCollection validations = sheet.Validations;
                int validationIndex = validations.Add(initialArea);
                Validation validation = validations[validationIndex];
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true;
                validation.Formula1 = "\"Red,Green,Blue\""; // quotes required for list literals
                validation.AlertStyle = ValidationAlertType.Stop;
                validation.ErrorTitle = "Invalid Color";
                validation.ErrorMessage = "Please select a color from the list.";
                validation.ShowError = true;

                // Fill the initial range with valid values for demonstration
                sheet.Cells["A2"].PutValue("Red");
                sheet.Cells["A3"].PutValue("Green");
                sheet.Cells["A4"].PutValue("Blue");
                sheet.Cells["A5"].PutValue("Red");

                Console.WriteLine("Initial validation applied to range A2:A5.");

                // ------------------------------------------------------------
                // 2. Insert a new row after the current validation range
                // ------------------------------------------------------------
                // Insert a row at index 5 (Excel row 6)
                sheet.Cells.InsertRows(5, 1);
                Console.WriteLine("Inserted a new row at position 6 (Excel row 6).");

                // ------------------------------------------------------------
                // 3. Expand the validation range to include the newly inserted row
                // ------------------------------------------------------------
                // Create a new area covering A2:A6
                CellArea expandedArea = CellArea.CreateCellArea(startRow: 1, startColumn: 0, endRow: 5, endColumn: 0);

                // Remove the old area (A2:A5) from the validation
                validation.RemoveArea(initialArea);

                // Add the expanded area (A2:A6) to the validation
                validation.AddArea(expandedArea);
                Console.WriteLine("Expanded validation to range A2:A6.");

                // Fill the newly added cell with a valid value
                sheet.Cells["A6"].PutValue("Green");

                // ------------------------------------------------------------
                // 4. Demonstrate that validation works for the new row
                // ------------------------------------------------------------
                // Attempt to put an invalid value (Excel will block it when opened)
                sheet.Cells["A6"].PutValue("Yellow");

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");

                // ------------------------------------------------------------
                // 6. Optional: Verify the validation areas programmatically
                // ------------------------------------------------------------
                Console.WriteLine("Current validation areas:");
                foreach (CellArea area in validation.Areas)
                {
                    Console.WriteLine(
                        $"Start: R{area.StartRow + 1}C{area.StartColumn + 1}, " +
                        $"End: R{area.EndRow + 1}C{area.EndColumn + 1}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}