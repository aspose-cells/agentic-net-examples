// Title: Add Excel date‑range validation for column N (01/01/2020‑12/31/2025) using Aspose.Cells for .NET C#
// Common Searches: Aspose.Cells C# set date validation for column N between 2020 and 2025 | how to restrict Excel column N to dates from Jan 1 2020 to Dec 31 2025 with Aspose.Cells | C# programmatically add data validation for whole column in .xlsx using Aspose.Cells | Aspose.Cells validation input message and error alert for date range | create date validation for all rows in column N using Aspose.Cells .NET API
// Tags: Aspose.Cells date validation between specific dates | C# apply data validation to entire column in Excel | Aspose.Cells set validation operator between | Excel column N date range restriction using Aspose.Cells | Aspose.Cells configure input and error messages for validation | Aspose.Cells CellArea whole column definition

using System;
using Aspose.Cells;

// The example creates a new workbook, defines a CellArea that spans every row of column N, adds a Date‑type validation with the Between operator, sets the allowed range to 1/1/2020‑12/31/2025, configures custom input and error messages, and saves the file as DateValidationDemo.xlsx.
class Program
{
    static void Main()
    {
        // Path where the resulting workbook will be saved
        const string outputPath = "DateValidationDemo.xlsx";

        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Define the validation area: entire column N (zero‑based column index 13)
        // Excel has 1,048,576 rows (0‑based index 0..1048575)
        CellArea dateArea = new CellArea
        {
            StartRow = 0,
            EndRow = 1048575,
            StartColumn = 13,   // Column N
            EndColumn = 13
        };

        // Add a new validation to the worksheet
        ValidationCollection validations = worksheet.Validations;
        int validationIndex = validations.Add(dateArea);
        Validation dateValidation = validations[validationIndex];

        // Configure the validation to allow dates between 01/01/2020 and 12/31/2025
        dateValidation.Type = ValidationType.Date;
        dateValidation.Operator = OperatorType.Between;
        // Excel date strings are locale‑dependent; using US format here.
        dateValidation.Formula1 = "1/1/2020";
        dateValidation.Formula2 = "12/31/2025";

        // Optional: show input message and error dialog
        dateValidation.ShowInput = true;
        dateValidation.InputTitle = "Enter a Date";
        dateValidation.InputMessage = "Please enter a date between 01/01/2020 and 12/31/2025.";
        dateValidation.ShowError = true;
        dateValidation.ErrorTitle = "Invalid Date";
        dateValidation.ErrorMessage = "The date must be within the allowed range.";

        // Save the workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error saving workbook: " + ex.Message);
        }
    }
}
