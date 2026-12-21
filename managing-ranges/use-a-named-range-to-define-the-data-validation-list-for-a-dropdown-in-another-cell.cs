// Title: Add a drop‑down list to a cell using a named range for data validation with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create data validation list from a named range | How to bind an Excel drop‑down to a named range using Aspose.Cells | C# set ValidationType.List with named range reference in Aspose.Cells | Define a named range and apply it to cell validation in Aspose.Cells .NET | Create an Excel drop‑down list from a named range with Aspose.Cells API
// Tags: Aspose.Cells named range data validation | C# Excel list validation using named range | Aspose.Cells ValidationType.List example | drop‑down list from named range Aspose.Cells | Excel workbook save Aspose.Cells .NET

using System;
using Aspose.Cells;

// The example creates a new workbook, defines a named range "FruitList" covering cells A1:A5, adds a List‑type data validation to cell B1 that references the named range, configures optional input and error messages, and saves the file as NamedRangeValidation.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate the cells that will be used for the named range (A1:A5)
        worksheet.Cells["A1"].PutValue("Apple");
        worksheet.Cells["A2"].PutValue("Banana");
        worksheet.Cells["A3"].PutValue("Cherry");
        worksheet.Cells["A4"].PutValue("Date");
        worksheet.Cells["A5"].PutValue("Elderberry");

        // Define a named range called "FruitList" that refers to A1:A5
        int nameIndex = workbook.Worksheets.Names.Add("FruitList");
        Name fruitName = workbook.Worksheets.Names[nameIndex];
        // The RefersTo string must include the sheet name and absolute references
        fruitName.RefersTo = "='Sheet1'!$A$1:$A$5";

        // Add a data validation to cell B1 that uses the named range as its list source
        ValidationCollection validations = worksheet.Validations;

        // Create a validation that applies to B1 (row 0, column 1)
        int validationIndex = validations.Add(new CellArea
        {
            StartRow = 0,
            StartColumn = 1,
            EndRow = 0,
            EndColumn = 1
        });
        Validation validation = validations[validationIndex];

        // Configure the validation as a List type that references the named range
        validation.Type = ValidationType.List;
        // Formula1 must be the named range prefixed with '=' and without quotes
        validation.Formula1 = "=FruitList";
        validation.InCellDropDown = true;

        // Optional user-friendly messages
        validation.ShowInput = true;
        validation.InputTitle = "Select Fruit";
        validation.InputMessage = "Choose a fruit from the drop‑down list.";
        validation.ShowError = true;
        validation.ErrorTitle = "Invalid Selection";
        validation.ErrorMessage = "Please select a value from the provided list.";

        // Save the workbook to a file
        string outputPath = "NamedRangeValidation.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
    }
}
