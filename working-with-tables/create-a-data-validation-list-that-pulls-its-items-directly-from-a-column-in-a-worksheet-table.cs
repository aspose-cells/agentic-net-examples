using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace DataValidationFromTable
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

                // Populate column A with sample items (the source list)
                string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                for (int i = 0; i < items.Length; i++)
                {
                    // Cells[row, column] uses zero‑based indexes
                    worksheet.Cells[i, 0].PutValue(items[i]); // A1, A2, ...
                }

                // Add a header for the table in A1
                worksheet.Cells[0, 0].PutValue("Fruit");

                // Define the range that will become a table (ListObject)
                int firstRow = 0;   // zero‑based
                int firstCol = 0;
                int totalRows = items.Length + 1; // header + data
                int totalCols = 1;

                // Add the table to the worksheet (hasHeaders = true)
                int tableIndex = worksheet.ListObjects.Add(
                    firstRow,
                    firstCol,
                    firstRow + totalRows - 1,
                    firstCol + totalCols - 1,
                    true);

                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "FruitsTable";   // Table name used in formulas
                // The ShowHeader property does not exist; the header row is already shown because hasHeaders = true
                table.ShowTableStyleFirstColumn = false;
                table.ShowTableStyleLastColumn = false;
                table.ShowTableStyleRowStripes = true;
                table.ShowTableStyleColumnStripes = false;

                // Apply a style to the table
                table.TableStyleType = TableStyleType.TableStyleMedium2;

                // Create a data validation list that pulls its items from the table column
                // Apply the validation to cell B2 (row index 1, column index 1)
                Cell targetCell = worksheet.Cells[1, 1]; // B2
                Validation validation = targetCell.GetValidation();

                // Set validation type to List and reference the table column
                validation.Type = ValidationType.List;
                validation.Formula1 = $"={table.DisplayName}[Fruit]";

                // Enable the drop‑down arrow in the cell
                validation.InCellDropDown = true;

                // Optional: show input message and error alert
                validation.ShowInput = true;
                validation.InputTitle = "Select a fruit";
                validation.InputMessage = "Choose a fruit from the list.";
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid selection";
                validation.ErrorMessage = "Please select a value from the provided list.";

                // Save the workbook
                string outputPath = "DataValidationFromTable.xlsx";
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