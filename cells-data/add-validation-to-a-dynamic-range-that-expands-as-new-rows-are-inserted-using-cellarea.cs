// Title: Expanding list validation for a dynamic range with CellArea after inserting rows in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# expand data validation range after inserting rows | add list validation to dynamic range using CellArea in Aspose.Cells | preserve Excel data validation when inserting rows programmatically with Aspose.Cells | C# example of updating validation areas after row insertion in Aspose.Cells | how to use Validation.AddArea with CellArea in Aspose.Cells .NET
// Tags: list validation with CellArea Aspose.Cells | dynamic validation range after row insertion | add validation area programmatically .NET | expand Excel data validation Aspose.Cells | preserve validation on inserted rows C#

using System;
using Aspose.Cells;

namespace DynamicValidationDemo
{
    // The example creates a workbook, applies a list validation (Apple, Banana, Cherry) to cells A1:A5 using a CellArea, inserts rows at specific positions, and expands the validation by adding new CellArea objects for the inserted rows. It then lists all validation areas and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some initial data in column A (0‑based index)
                for (int i = 0; i < 5; i++)
                {
                    sheet.Cells[i, 0].PutValue($"Item {i + 1}");
                }

                // 3. Create a list validation for the initial range A1:A5
                //    The validation will allow only the values "Apple", "Banana", "Cherry"
                ValidationCollection validations = sheet.Validations;
                CellArea initialArea = CellArea.CreateCellArea(0, 0, 4, 0); // rows 0‑4, column 0
                int validationIndex = validations.Add(initialArea);
                Validation validation = validations[validationIndex];
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true;
                validation.Formula1 = "\"Apple,Banana,Cherry\"";

                Console.WriteLine("Initial validation applied to range A1:A5.");

                // 4. Insert a new row at position 3 (zero‑based, i.e., between rows 3 and 4)
                //    After insertion the sheet will have rows: 0‑2, new row 3, old rows 3‑4 become 4‑5
                int insertRow = 3;
                int rowsToInsert = 1;
                sheet.Cells.InsertRows(insertRow, rowsToInsert);
                Console.WriteLine($"Inserted {rowsToInsert} row(s) at index {insertRow}.");

                // 5. Expand the validation to cover the newly inserted row(s)
                //    Because Aspose.Cells automatically shifts existing validation areas,
                //    we only need to add a new area that corresponds to the inserted rows.
                CellArea newArea = new CellArea
                {
                    StartRow = insertRow,
                    EndRow = insertRow + rowsToInsert - 1,
                    StartColumn = 0,
                    EndColumn = 0
                };
                validation.AddArea(newArea);
                Console.WriteLine($"Extended validation to include rows {insertRow + 1} to {insertRow + rowsToInsert} in column A.");

                // 6. Demonstrate a second insertion to show continuous expansion
                insertRow = 6; // after the previous insertion the data ends at row 5
                rowsToInsert = 2;
                sheet.Cells.InsertRows(insertRow, rowsToInsert);
                Console.WriteLine($"Inserted {rowsToInsert} row(s) at index {insertRow}.");

                // Add the new rows to the validation
                CellArea secondNewArea = new CellArea
                {
                    StartRow = insertRow,
                    EndRow = insertRow + rowsToInsert - 1,
                    StartColumn = 0,
                    EndColumn = 0
                };
                validation.AddArea(secondNewArea);
                Console.WriteLine($"Extended validation to include rows {insertRow + 1} to {insertRow + rowsToInsert} in column A.");

                // 7. Output all validation areas for verification
                Console.WriteLine("\nCurrent validation areas:");
                foreach (CellArea area in validation.Areas)
                {
                    Console.WriteLine($"StartRow: {area.StartRow + 1}, EndRow: {area.EndRow + 1}, " +
                                      $"StartColumn: {area.StartColumn + 1}, EndColumn: {area.EndColumn + 1}");
                }

                // 8. Save the workbook to verify the result manually if needed
                string outFile = "DynamicValidationDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved as '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
