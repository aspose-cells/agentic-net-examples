using System;
using Aspose.Cells;

namespace ListValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare a worksheet that will hold the list values
                // -------------------------------------------------
                Worksheet listSheet = workbook.Worksheets[workbook.Worksheets.Add()];
                listSheet.Name = "Lists";

                // Fill the list values in column A (e.g., A1:A5)
                string[] statusValues = { "Open", "In Progress", "Closed", "Pending", "Cancelled" };
                for (int i = 0; i < statusValues.Length; i++)
                {
                    listSheet.Cells[i, 0].PutValue(statusValues[i]); // Column A = index 0
                }

                // -------------------------------------------------
                // 2. Define a named range "StatusList" that points to the list values
                // -------------------------------------------------
                // Build the address of the range (e.g., Lists!$A$1:$A$5)
                string listAddress = $"'{listSheet.Name}'!$A$1:$A${statusValues.Length}";
                // Add the name to the workbook's name collection (single‑parameter overload)
                int nameIndex = workbook.Worksheets.Names.Add("StatusList");
                Name statusName = workbook.Worksheets.Names[nameIndex];
                // The RefersTo string must start with '='
                statusName.RefersTo = $"={listAddress}";

                // -------------------------------------------------
                // 3. Prepare the worksheet where validation will be applied
                // -------------------------------------------------
                Worksheet dataSheet = workbook.Worksheets[0]; // default first sheet
                dataSheet.Name = "Data";

                // Optionally, add a header for column I
                dataSheet.Cells[0, 8].PutValue("Status"); // Column I = index 8

                // -------------------------------------------------
                // 4. Create a List validation for column I (I2:I100)
                // -------------------------------------------------
                // Define the area to which the validation applies (rows 2‑100 in column I)
                CellArea area = new CellArea
                {
                    StartRow = 1,   // Row 2 (zero‑based)
                    EndRow = 99,    // Row 100
                    StartColumn = 8, // Column I
                    EndColumn = 8
                };

                // Add a new validation rule for the defined area
                int validationIndex = dataSheet.Validations.Add(area);
                Validation validation = dataSheet.Validations[validationIndex];

                // Set the validation type to List and use the named range as the source
                validation.Type = ValidationType.List;
                validation.Formula1 = "StatusList";

                // Optional: configure error messages
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid Status";
                validation.ErrorMessage = "Please select a status from the drop‑down list.";
                validation.AlertStyle = ValidationAlertType.Stop;

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                string outputPath = "ListValidationDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Column I now contains a drop‑down list sourced from the named range 'StatusList'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}