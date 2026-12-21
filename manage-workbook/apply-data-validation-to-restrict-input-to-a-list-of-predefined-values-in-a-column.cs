// Title: Create an in‑cell drop‑down list using List data validation for an entire column with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add list data validation to a whole column | how to generate an in‑cell dropdown list for column A using Aspose.Cells | set list‑type validation formula with comma‑separated values in Aspose.Cells .NET | apply data validation with predefined values to Excel column using Aspose.Cells | C# Aspose.Cells example for column‑wide list validation with error messages
// Tags: list data validation Aspose.Cells C# | column‑wide in‑cell dropdown Excel | validation formula comma separated values Aspose.Cells | set input and error messages Aspose.Cells validation | apply validation to column A Aspose.Cells

using System;
using Aspose.Cells;

namespace DataValidationExample
{
    // The sample creates a new workbook, defines a fruit list, and applies a List‑type data validation with an in‑cell drop‑down to column A (rows 1‑1000). It configures friendly input and error messages, enables the drop‑down arrow, and saves the file as DataValidationList.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = "DataValidationList.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "ValidationSheet";

                // Define the list of allowed values
                string[] allowedValues = new string[] { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                // Join the values into a comma‑separated string as required by the List validation type
                string listFormula = string.Join(",", allowedValues);

                // Access the validation collection of the worksheet
                ValidationCollection validations = worksheet.Validations;

                // Add a new validation rule (the Add method returns the index of the new rule)
                int validationIndex = validations.Add();

                // Retrieve the newly created Validation object
                Validation validation = validations[validationIndex];

                // Set the validation type to List and assign the comma‑separated list
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true; // Show the drop‑down arrow in the cell
                validation.Formula1 = listFormula;

                // Define the area to which the validation applies.
                // Here we apply it to the whole column A (from row 1 to row 1000)
                CellArea area = new CellArea
                {
                    StartRow = 0,          // Row index is zero‑based (0 = first row)
                    EndRow = 999,          // Adjust as needed; 999 = row 1000
                    StartColumn = 0,       // Column A (0‑based)
                    EndColumn = 0
                };
                validation.AddArea(area);

                // Optional: set a friendly input message that appears when the cell is selected
                validation.ShowInput = true;
                validation.InputTitle = "Select Fruit";
                validation.InputMessage = "Please choose a fruit from the list.";

                // Optional: set an error message that appears when an invalid value is entered
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid Entry";
                validation.ErrorMessage = "The value you entered is not in the allowed list.";

                // Save the workbook to the specified file
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Data validation applied to column A (rows 1‑1000).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
