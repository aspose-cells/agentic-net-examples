// Title: Create a custom data validation in Aspose.Cells for .NET that restricts formulas to a predefined named range
// Common Searches: Aspose.Cells C# custom validation to allow only formulas referencing a named range | How to enforce formula references within a named range using Aspose.Cells for .NET | C# Aspose.Cells set data validation rule that checks FORMULATEXT against a defined name | Validate that entered formulas point to cells in a specific named range with Aspose.Cells | Aspose.Cells example restrict formula entry to B1:B5 named range
// Tags: named range based custom validation Aspose.Cells | FORMULATEXT based formula check C# | cell area data validation Aspose.Cells | validation.SetFormula1 custom formula .NET | limit formula entry to specific range Aspose.Cells

using System;
using Aspose.Cells;

namespace DataValidationWithNamedRange
{
    // The example creates a workbook, defines a named range (B1:B5), and applies a custom validation to cells C1:C5 that uses a FORMULATEXT‑based formula to ensure any entered formula references only cells inside the named range, then saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "DataValidation_NamedRange.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // 2. Populate sample data in the range that will become the named range (B1:B5)
                for (int i = 0; i < 5; i++)
                {
                    sheet.Cells[i, 1].PutValue($"Item{i + 1}");
                }

                // 3. Define a named range called "MyRange" that refers to B1:B5
                //    Add the name first, then set its RefersTo property.
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name myRange = workbook.Worksheets.Names[nameIndex];
                myRange.RefersTo = $"='{sheet.Name}'!$B$1:$B$5";

                // 4. Define the area where we want to apply the validation (C1:C5)
                CellArea validationArea = CellArea.CreateCellArea(0, 2, 4, 2); // rows 0‑4, column 2 (C)

                // 5. Add a new validation to the worksheet
                ValidationCollection validations = sheet.Validations;
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // 6. Configure the validation:
                //    - Type: Custom (allows us to supply a formula)
                //    - Formula1: checks whether the formula entered references only cells inside "MyRange".
                validation.Type = ValidationType.Custom;
                validation.Operator = OperatorType.None; // not used for Custom type
                validation.InCellDropDown = false; // no dropdown needed for custom validation

                // Build the custom formula string.
                string customFormula = "=ISNUMBER(MATCH(LEFT(FORMULATEXT(C1),FIND(\"!\",FORMULATEXT(C1))-1),MyRange,0))";

                // Set the formula (A1 style, not locale‑specific)
                validation.SetFormula1(customFormula, isR1C1: false, isLocal: false);

                // Optional: user‑friendly messages
                validation.InputTitle = "Enter a formula";
                validation.InputMessage = "Formula must reference a cell inside the named range \"MyRange\" (B1:B5).";
                validation.ErrorTitle = "Invalid Formula";
                validation.ErrorMessage = "The formula you entered does not reference a cell within the allowed range.";
                validation.ShowInput = true;
                validation.ShowError = true;

                // 7. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
