using System;
using Aspose.Cells;
using Aspose.Cells.Json;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // 2. Populate some sample data (optional, just for context)
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["A4"].PutValue("Carrot");

            // 3. Add a data validation rule to column B (cells B2:B10)
            //    The rule allows only the values "Fruit" or "Vegetable"
            // Define the target range using CellArea
            CellArea validationArea = new CellArea
            {
                StartRow = 1,   // B2 (zero‑based index)
                StartColumn = 1,
                EndRow = 9,     // B10
                EndColumn = 1
            };

            // Add the validation for the specified area
            int validationIndex = sheet.Validations.Add(validationArea);
            Validation validation = sheet.Validations[validationIndex];

            // Set the validation type to List and define allowed values
            validation.Type = ValidationType.List;
            validation.Formula1 = "\"Fruit,Vegetable\"";

            // Optional: customize the error message shown in Excel
            validation.ShowError = true;
            validation.ErrorTitle = "Invalid Category";
            validation.ErrorMessage = "Please select either \"Fruit\" or \"Vegetable\" from the drop‑down list.";

            // 4. Export the workbook to a JSON file
            string jsonOutputPath = "DataSheet.json";
            workbook.Save(jsonOutputPath, SaveFormat.Json);

            Console.WriteLine($"Workbook successfully saved as JSON to \"{jsonOutputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}