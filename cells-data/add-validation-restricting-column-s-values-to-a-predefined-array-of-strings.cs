// Title: Apply a list‑type data validation to column S (fruit list) in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to add a dropdown list validation to column S in an .xlsx file | C# create list validation for a specific column using Aspose.Cells Workbook | Set allowed values for Excel column S with Aspose.Cells validation collection | Generate a fruit selection dropdown in Excel via Aspose.Cells C# example | Define a CellArea and apply list validation in Aspose.Cells for .NET
// Tags: list validation Aspose.Cells C# | column S data validation Excel | CellArea range validation Aspose.Cells | in‑cell dropdown Aspose.Cells | allowed values array validation .NET

using System;
using Aspose.Cells;

namespace AsposeCellsValidationExample
{
    // The example creates a new workbook, defines an array of fruit names, builds a comma‑separated list, and uses a CellArea covering column S (rows 0‑999) to add a List‑type validation with an in‑cell dropdown. Custom input and error messages are set, and the workbook is saved as ValidatedWorkbook.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Define the path where the workbook will be saved.
            // Adjust the path as needed for your environment.
            string outputPath = "ValidatedWorkbook.xlsx";

            try
            {
                // 1. Create a new workbook (or load an existing one if required).
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet (index 0).
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // 3. Define the allowed list of strings for column S.
                string[] allowedValues = new string[] { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                // Build a comma‑separated string as required by the List validation type.
                string listFormula = string.Join(",", allowedValues);

                // 4. Create a CellArea that covers column S (index 18) for rows 0 through 999.
                // Adjust the end row if you need a larger range.
                int startRow = 0;
                int endRow = 999;          // Example: first 1000 rows.
                int columnSIndex = 18;     // Column S (0‑based index).
                CellArea validationArea = CellArea.CreateCellArea(startRow, columnSIndex, endRow, columnSIndex);

                // 5. Add a new validation to the worksheet.
                ValidationCollection validations = worksheet.Validations;
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];

                // 6. Configure the validation as a List type.
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true;          // Show dropdown arrow.
                validation.Formula1 = listFormula;        // Set the allowed values.

                // Optional: Customize messages.
                validation.ShowInput = true;
                validation.InputTitle = "Select a Fruit";
                validation.InputMessage = "Please choose a fruit from the list.";
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid Entry";
                validation.ErrorMessage = "The value entered is not in the permitted list.";

                // 7. Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Column S now accepts only the following values: {listFormula}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.Error.WriteLine("An error occurred while creating the validation:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
