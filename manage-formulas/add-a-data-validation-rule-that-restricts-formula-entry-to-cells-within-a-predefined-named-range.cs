// Title: Add a custom data validation that limits formulas to a predefined named range using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create data validation that only allows a specific named range formula | restrict user‑entered formulas to a predefined named range with Aspose.Cells .NET | set custom validation using FORMULATEXT in an Aspose.Cells workbook | apply validation to cells C1:C5 to enforce the =AllowedRange formula in Aspose.Cells | define a global named range and use it in a validation rule with Aspose.Cells
// Tags: Aspose.Cells custom validation using FORMULATEXT | named range enforcement in Excel via Aspose.Cells | validation rule for specific formula Aspose.Cells .NET | cell area validation C1:C5 Aspose.Cells | input and error message configuration Aspose.Cells validation

using System;
using System.IO;
using Aspose.Cells;

namespace DataValidationWithNamedRange
{
    // The example creates a new workbook, defines a global named range "AllowedRange" (B1:B5), and adds a custom data validation to cells C1:C5 that permits only the exact formula "=AllowedRange" by leveraging the FORMULATEXT function. It also configures user‑friendly input and error messages before saving the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "DataValidationNamedRangeDemo.xlsx";

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Define a named range "AllowedRange" that contains cells B1:B5
                // ------------------------------------------------------------
                // Fill some sample data in the allowed range
                for (int i = 0; i < 5; i++)
                {
                    sheet.Cells[i, 1].PutValue($"Item{i + 1}");
                }

                // Create the named range (B1:B5)
                int firstRow = 0;      // zero‑based index
                int firstColumn = 1;   // column B
                int totalRows = 5;
                int totalColumns = 1;
                CellArea rangeArea = CellArea.CreateCellArea(
                    firstRow,
                    firstColumn,
                    firstRow + totalRows - 1,
                    firstColumn + totalColumns - 1);

                // Convert CellArea to address string (e.g., "B1:B5")
                string rangeAddress = rangeArea.ToString();

                // Add the named range to the workbook's global Names collection
                // (Names are accessed via the Worksheets collection)
                int nameIndex = workbook.Worksheets.Names.Add("AllowedRange");
                Name allowedName = workbook.Worksheets.Names[nameIndex];
                allowedName.RefersTo = rangeAddress;

                // ------------------------------------------------------------
                // 2. Add a custom data validation rule that restricts formula entry
                //    to the exact formula "=AllowedRange"
                // ------------------------------------------------------------
                // Target cells where the validation will be applied (C1:C5)
                int targetFirstRow = 0;
                int targetFirstColumn = 2; // column C
                int targetLastRow = 4;
                int targetLastColumn = 2;

                CellArea validationArea = CellArea.CreateCellArea(
                    targetFirstRow,
                    targetFirstColumn,
                    targetLastRow,
                    targetLastColumn);

                // Add a new validation to the worksheet
                ValidationCollection validations = sheet.Validations;
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // Set the validation type to Custom
                validation.Type = ValidationType.Custom;

                // Build the custom formula.
                // The formula uses FORMULATEXT to obtain the entered formula of the cell itself.
                // It then checks whether the formula string equals "=AllowedRange".
                string customFormula = "=FORMULATEXT(C1)=\"=AllowedRange\"";

                // Apply the formula (A1 notation, non‑local format)
                validation.SetFormula1(customFormula, false, false);

                // Optional: Provide user‑friendly messages
                validation.ShowInput = true;
                validation.InputTitle = "Enter Formula";
                validation.InputMessage = "Only the formula =AllowedRange is permitted.";
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid Formula";
                validation.ErrorMessage = "The entered formula must be exactly =AllowedRange.";

                // ------------------------------------------------------------
                // 3. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
