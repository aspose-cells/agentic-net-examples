// Title: Create an in‑cell dropdown list for column H in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to add a list validation dropdown to column H with Aspose.Cells in C# | Aspose.Cells enable in‑cell dropdown for a specific column range | C# set Validation.InCellDropDown property for Excel column H using Aspose | create data validation list for H1:H100 in Aspose.Cells .NET | Aspose.Cells example for list‑type validation with dropdown in Excel
// Tags: Aspose.Cells list validation API | C# enable in‑cell dropdown | Excel column H validation range | CellArea usage Aspose.Cells | Aspose.Cells workbook save with validation

using System;
using Aspose.Cells;

// The example creates a new workbook, defines the cell area H1:H100, adds a list‑type data validation with predefined options, enables the in‑cell dropdown, configures optional input and error messages, and saves the workbook as an .xlsx file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing one if needed)
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the validation area for column H (e.g., H1:H100)
            // Row indices are zero‑based, column H is index 7
            CellArea area = CellArea.CreateCellArea(0, 7, 99, 7); // rows 0‑99, column 7 (H)

            // Add a validation to the worksheet for the defined area
            ValidationCollection validations = worksheet.Validations;
            int validationIndex = validations.Add(area);
            Validation validation = validations[validationIndex];

            // Set validation type to List and provide the list of acceptable values
            validation.Type = ValidationType.List;
            validation.Formula1 = "Option1,Option2,Option3";

            // Enable the in‑cell dropdown list
            validation.InCellDropDown = true;

            // Optional: configure input and error messages
            validation.ShowInput = true;
            validation.InputTitle = "Select an option";
            validation.InputMessage = "Choose a value from the dropdown list.";
            validation.ShowError = true;
            validation.ErrorTitle = "Invalid entry";
            validation.ErrorMessage = "Please select a value from the list.";

            // Save the workbook
            string outputPath = "ColumnH_InCellDropdown.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}
