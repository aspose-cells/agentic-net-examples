using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsDataValidationExample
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

                // -------------------------------------------------
                // 1. Create the source table that holds the allowed values
                // -------------------------------------------------
                // Fill header
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("AllowedValues");

                // Fill some sample data (IDs are irrelevant, we only need the list values)
                string[] allowedValues = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                for (int i = 0; i < allowedValues.Length; i++)
                {
                    worksheet.Cells[i + 1, 0].PutValue(i + 1);               // ID column
                    worksheet.Cells[i + 1, 1].PutValue(allowedValues[i]);   // AllowedValues column
                }

                // Define the range for the source table (including header)
                string sourceRange = $"A1:B{allowedValues.Length + 1}";
                int sourceTableIndex = worksheet.ListObjects.Add("SourceTable", sourceRange, true);
                ListObject sourceTable = worksheet.ListObjects[sourceTableIndex];
                sourceTable.ShowHeaderRow = true; // Show the header row

                // -------------------------------------------------
                // 2. Create the target table where users will input data
                // -------------------------------------------------
                // Fill header for target table
                worksheet.Cells["D1"].PutValue("RecordID");
                worksheet.Cells["E1"].PutValue("Fruit");

                // Define the range for the target table (including header)
                string targetRange = "D1:E6";
                int targetTableIndex = worksheet.ListObjects.Add("TargetTable", targetRange, true);
                ListObject targetTable = worksheet.ListObjects[targetTableIndex];
                targetTable.ShowHeaderRow = true; // Show the header row

                // -------------------------------------------------
                // 3. Add data‑validation to the "Fruit" column of the target table
                // -------------------------------------------------
                // The validation will restrict entries to the values present in SourceTable[AllowedValues]
                string listFormula = "=SourceTable[AllowedValues]";

                // Define the area that the validation applies to – the "Fruit" column (E) rows 2‑6
                CellArea validationArea = CellArea.CreateCellArea(1, 4, 5, 4); // rows 2-6, column 5 (zero‑based index 4)

                // Add a new validation that applies to the defined area
                ValidationCollection validations = worksheet.Validations;
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // Configure validation properties
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true;   // Show the drop‑down arrow
                validation.ShowInput = true;       // Optional: show input message
                validation.ShowError = true;       // Optional: show error message
                validation.Formula1 = listFormula; // Reference the source list

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                string outputPath = "DataValidationWithTableReference.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – do not hide failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}