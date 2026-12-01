// Title: Create a list‑type data validation that uses a hidden named range in an Excel workbook with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add dropdown validation from a hidden named range | how to reference a workbook named range in data validation using Aspose.Cells | C# generate Excel file with list validation based on a named range | Aspose.Cells create hidden sheet for lookup values and apply list validation | set data validation list formula to a named range in Aspose.Cells .NET
// Tags: Aspose.Cells list‑type validation using named range | hidden lookup worksheet for validation Aspose.Cells | C# define global name collection Aspose.Cells | Excel data validation list formula Aspose.Cells | create named range referencing hidden sheet .NET

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, adds a hidden "Lookup" sheet populated with sample codes, defines a global named range "ValidCodes" that points to that list, applies a list‑type data validation to cells B2:B20 on the "Data" sheet using the named range, and saves the workbook as DataValidationWithNamedRange.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet mainSheet = workbook.Worksheets[0];
            mainSheet.Name = "Data";

            // 2. Create a hidden sheet that will hold the list of valid codes.
            int lookupSheetIndex = workbook.Worksheets.Add();
            Worksheet lookupSheet = workbook.Worksheets[lookupSheetIndex];
            lookupSheet.Name = "Lookup";
            lookupSheet.IsVisible = false; // hide the sheet

            // Populate the lookup sheet with sample codes.
            string[] validCodes = { "A001", "B002", "C003", "D004", "E005" };
            for (int i = 0; i < validCodes.Length; i++)
            {
                // Cells are zero‑based: row i, column 0 (A column).
                lookupSheet.Cells[i, 0].PutValue(validCodes[i]);
            }

            // 3. Define a named range "ValidCodes" that points to the list above.
            // The formula must be an absolute reference to the range on the lookup sheet.
            string namedRangeFormula = "='Lookup'!$A$1:$A$5";

            // Add the name to the workbook's global name collection.
            // Use the overload that adds only the name, then set RefersTo.
            int nameIdx = workbook.Worksheets.Names.Add("ValidCodes");
            Name namedRange = workbook.Worksheets.Names[nameIdx];
            namedRange.RefersTo = namedRangeFormula;

            // 4. Apply a data‑validation rule to a target area (B2:B20) that restricts input to the named range.
            CellArea validationArea = new CellArea
            {
                StartRow = 1,   // Row 2 (zero‑based)
                EndRow = 19,    // Row 20
                StartColumn = 1, // Column B
                EndColumn = 1   // Column B
            };

            ValidationCollection validations = mainSheet.Validations;
            int validationIndex = validations.Add(validationArea);
            Validation validation = validations[validationIndex];

            validation.Type = ValidationType.List;
            validation.Formula1 = "=ValidCodes"; // reference the named range
            validation.InCellDropDown = true;

            // Optional UI messages.
            validation.ShowInput = true;
            validation.InputTitle = "Select Code";
            validation.InputMessage = "Choose a code from the predefined list.";
            validation.ShowError = true;
            validation.ErrorTitle = "Invalid Code";
            validation.ErrorMessage = "The entered value is not in the list of valid codes.";

            // 5. Save the workbook.
            string outputPath = "DataValidationWithNamedRange.xlsx";
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
