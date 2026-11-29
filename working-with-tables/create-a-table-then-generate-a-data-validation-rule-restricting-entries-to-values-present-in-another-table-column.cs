// Title: Generate an Excel table with a dropdown list validation that pulls values from another table column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create data validation list that references a table column | how to use a named range for dropdown validation in an Aspose.Cells workbook | C# add list‑type validation to cells based on another ListObject in Excel | create source and target tables with Aspose.Cells and link validation to a named range | apply in‑cell dropdown from a separate table using Aspose.Cells .NET
// Tags: Aspose.Cells list validation with named range | C# create Excel ListObject source table | Aspose.Cells data validation referencing another table | Excel dropdown list from source column using Aspose.Cells | Aspose.Cells workbook save with validation rules

using System;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject

namespace DataValidationExample
{
    // The example demonstrates how to build a new workbook, define a source table containing allowed values, create a named range that points to the source column, set up a target table, and apply a list‑type data validation to the target column cells that references the named range. The workbook is then saved as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // -------------------------------------------------
                // 1. Create the source table (list of allowed values)
                // -------------------------------------------------
                // Header in A1
                sheet.Cells["A1"].PutValue("AllowedValues");
                // Sample values in A2:A6
                string[] sourceValues = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                for (int i = 0; i < sourceValues.Length; i++)
                {
                    // Row i+2, Column A (zero‑based column index 0)
                    sheet.Cells[i + 1, 0].PutValue(sourceValues[i]);
                }

                // Convert the range A1:A6 into a ListObject (Excel Table)
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int sourceTableIndex = sheet.ListObjects.Add(0, 0, sourceValues.Length + 1, 1, true);
                ListObject sourceTable = sheet.ListObjects[sourceTableIndex];
                sourceTable.DisplayName = "SourceTable";
                sourceTable.ShowHeaderRow = true;
                sourceTable.ShowTableStyleFirstColumn = false;
                sourceTable.ShowTableStyleLastColumn = false;
                sourceTable.ShowTableStyleRowStripes = true;
                sourceTable.ShowTableStyleColumnStripes = false;

                // -------------------------------------------------
                // 2. Create a named range that points to the source column (excluding header)
                // -------------------------------------------------
                // Define the address of the source values (A2:A6)
                string sourceRangeAddress = $"='{sheet.Name}'!$A$2:$A${sourceValues.Length + 1}";
                // Add the named range to the workbook
                int nameIndex = workbook.Worksheets.Names.Add("SourceValues");
                Name sourceName = workbook.Worksheets.Names[nameIndex];
                sourceName.RefersTo = sourceRangeAddress;

                // -------------------------------------------------
                // 3. Create the target table where validation will be applied
                // -------------------------------------------------
                // Header in C1
                sheet.Cells["C1"].PutValue("SelectedValue");
                // Create empty rows for user input (C2:C6)
                int targetRows = sourceValues.Length; // same number of rows for demonstration
                // Only one column (C), so totalColumns = 1
                int targetTableIndex = sheet.ListObjects.Add(0, 2, targetRows + 1, 1, true);
                ListObject targetTable = sheet.ListObjects[targetTableIndex];
                targetTable.DisplayName = "TargetTable";
                targetTable.ShowHeaderRow = true;
                targetTable.ShowTableStyleFirstColumn = false;
                targetTable.ShowTableStyleLastColumn = false;
                targetTable.ShowTableStyleRowStripes = true;
                targetTable.ShowTableStyleColumnStripes = false;

                // -------------------------------------------------
                // 4. Apply data validation (list) to the target column cells (C2:C6)
                // -------------------------------------------------
                // Define the area for validation (C2:C6)
                CellArea validationArea = new CellArea
                {
                    StartRow = 1,               // Row 2 (zero‑based)
                    EndRow = targetRows,        // Row targetRows+1 (zero‑based)
                    StartColumn = 2,           // Column C (zero‑based)
                    EndColumn = 2
                };

                // Add a new validation rule to the worksheet
                ValidationCollection validations = sheet.Validations;
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // Configure the validation as a list that references the named range
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true;
                // Formula must start with '=' when referencing a named range
                validation.Formula1 = "=SourceValues";

                // Optional: user messages
                validation.ShowInput = true;
                validation.InputTitle = "Choose a value";
                validation.InputMessage = "Select a value from the drop‑down list.";
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid entry";
                validation.ErrorMessage = "Please select a value that exists in the source list.";

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                string outputPath = "DataValidationExample.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The 'SelectedValue' column now only accepts entries from the 'AllowedValues' list.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
