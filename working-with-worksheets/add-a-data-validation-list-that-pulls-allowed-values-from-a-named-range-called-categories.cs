using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Populate the cells that will serve as the source list.
            //    In this example we place the list in column A (A1:A3).
            // -----------------------------------------------------------------
            worksheet.Cells["A1"].PutValue("Fruit");
            worksheet.Cells["A2"].PutValue("Vegetable");
            worksheet.Cells["A3"].PutValue("Dairy");

            // -----------------------------------------------------------------
            // 3. Define a named range called "Categories" that refers to A1:A3.
            // -----------------------------------------------------------------
            int nameIdx = workbook.Worksheets.Names.Add("Categories");
            Name categoriesName = workbook.Worksheets.Names[nameIdx];
            // The RefersTo string must include the sheet name.
            categoriesName.RefersTo = $"{worksheet.Name}!$A$1:$A$3";

            // -----------------------------------------------------------------
            // 4. Add a data‑validation list that pulls its allowed values from
            //    the named range "Categories". The validation will be applied
            //    to cells B1:B5 (column B, rows 1‑5).
            // -----------------------------------------------------------------
            // Define the target area for the validation.
            CellArea validationArea = CellArea.CreateCellArea(
                startRow: 0,   // Row 1 (zero‑based)
                startColumn: 1, // Column B (zero‑based)
                endRow: 4,     // Row 5
                endColumn: 1); // Column B

            ValidationCollection validations = worksheet.Validations;
            int validationIdx = validations.Add(validationArea);
            Validation validation = validations[validationIdx];

            // Configure the validation as a List type that uses the named range.
            validation.Type = ValidationType.List;
            // Formula1 must start with '=' when referencing a named range.
            validation.Formula1 = "=Categories";
            validation.InCellDropDown = true;

            // Optional user‑friendly messages.
            validation.ShowInput = true;
            validation.InputTitle = "Select Category";
            validation.InputMessage = "Choose a category from the drop‑down list.";
            validation.ShowError = true;
            validation.ErrorTitle = "Invalid Entry";
            validation.ErrorMessage = "Please select a value from the predefined list.";

            // -----------------------------------------------------------------
            // 5. Save the workbook to disk.
            // -----------------------------------------------------------------
            const string outputPath = "DataValidationWithNamedRange.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}