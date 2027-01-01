// Title: Add a dropdown list data validation to a cell range in Aspose.Cells for .NET using a hidden named range "ValidCodes"
// Common Searches: how to create a dropdown list validation from a hidden named range with Aspose.Cells in C# | Aspose.Cells C# set data validation list source to a named range | programmatically hide a worksheet that stores validation list in Aspose.Cells | define a named range and use it for list validation in an Aspose.Cells workbook | C# Aspose.Cells restrict cell input to predefined codes using a named range
// Tags: aspocells list-type data validation using named range | c# aspocells hidden worksheet for validation source | aspocells define named range programmatically | aspocells apply dropdown validation to cell area | aspocells save workbook with data validation

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, adds a hidden sheet called "Lists" that holds valid codes, defines a named range "ValidCodes" pointing to those codes, and applies a list‑type data validation with an in‑cell dropdown to cells B2:B10 on the "Data" sheet. The hidden sheet is concealed before saving the workbook as an .xlsx file.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet targetSheet = workbook.Worksheets[0];
            targetSheet.Name = "Data";

            // 2. Create a hidden sheet that will hold the list of valid codes.
            int listSheetIdx = workbook.Worksheets.Add();
            Worksheet listSheet = workbook.Worksheets[listSheetIdx];
            listSheet.Name = "Lists";

            // Sample valid codes – replace or extend as needed.
            string[] validCodes = { "A001", "B002", "C003", "D004" };
            for (int i = 0; i < validCodes.Length; i++)
            {
                // Put each code in column A of the hidden sheet.
                listSheet.Cells[i, 0].PutValue(validCodes[i]);
            }

            // 3. Define a named range "ValidCodes" that points to the list.
            // Build the address string, e.g. Lists!$A$1:$A$4
            string address = $"Lists!$A$1:$A${validCodes.Length}";
            // Add the name and set its reference.
            int nameIdx = workbook.Worksheets.Names.Add("ValidCodes");
            Name namedRange = workbook.Worksheets.Names[nameIdx];
            namedRange.RefersTo = $"={address}";

            // 4. Apply a List‑type data validation to the desired cells (B2:B10).
            CellArea validationArea = CellArea.CreateCellArea(1, 1, 9, 1); // rows 2‑10, column B (zero‑based)
            ValidationCollection validations = targetSheet.Validations;
            int validationIdx = validations.Add(validationArea);
            Validation validation = validations[validationIdx];

            // Configure the validation.
            validation.Type = ValidationType.List;
            validation.Formula1 = "=ValidCodes";
            validation.InCellDropDown = true;
            validation.ShowInput = true;
            validation.InputTitle = "Select Code";
            validation.InputMessage = "Choose a code from the predefined list.";
            validation.ShowError = true;
            validation.ErrorTitle = "Invalid Code";
            validation.ErrorMessage = "The entered value is not in the allowed list.";

            // 5. Hide the sheet that contains the source list.
            listSheet.IsVisible = false;

            // 6. Save the workbook.
            string outputPath = "DataValidationWithNamedRange.xlsx";

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
