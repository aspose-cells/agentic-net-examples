// Title: Create a time‑range data validation (09:00‑17:00) for column T with Aspose.Cells in C#
// Common Searches: how to set Excel column T to accept only times between 09:00 and 17:00 using Aspose.Cells C# | Aspose.Cells C# data validation for business hours in a specific column | C# code to add time validation to column T in an XLSX workbook with Aspose.Cells | restrict user input to 9am‑5pm time range in Excel using Aspose.Cells .NET | apply time between validation to a column programmatically with Aspose.Cells
// Tags: Aspose.Cells time range validation C# | Excel column T data validation .NET | apply between operator validation Aspose.Cells | C# set validation formula for time values | restrict column input to business hours Excel

using System;
using Aspose.Cells;

namespace TimeValidationDemo
{
    // The example creates a new workbook, defines a CellArea covering rows 0‑1000 of column T, adds a Validation of type Time with the Between operator, sets Formula1 to "09:00:00" and Formula2 to "17:00:00", configures input and error messages, and saves the file as TimeValidationDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the validation area: entire column T (index 19)
                // For demonstration we limit rows to 0‑1000; adjust as needed.
                int startRow = 0;
                int endRow = 1000; // Excel supports up to 1,048,575 rows
                int columnIndex = 19; // Column T (A=0)

                CellArea area = new CellArea
                {
                    StartRow = startRow,
                    EndRow = endRow,
                    StartColumn = columnIndex,
                    EndColumn = columnIndex
                };

                // Access the validations collection and add a new validation for the area
                ValidationCollection validations = worksheet.Validations;
                int validationIndex = validations.Add(area);
                Validation validation = validations[validationIndex];

                // Configure the validation to allow only times between 09:00 and 17:00
                validation.Type = ValidationType.Time;
                validation.Operator = OperatorType.Between;
                // Excel stores times as fractions of a day; using string literals works as well.
                validation.Formula1 = "09:00:00";
                validation.Formula2 = "17:00:00";

                // Optional: provide user-friendly messages
                validation.InputTitle = "Enter Time";
                validation.InputMessage = "Please enter a time between 09:00 and 17:00.";
                validation.ErrorTitle = "Invalid Time";
                validation.ErrorMessage = "The time must be between 09:00 and 17:00.";
                validation.ShowInput = true;
                validation.ShowError = true;

                // Save the workbook
                string outputPath = "TimeValidationDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Column T now accepts only time values between 09:00 and 17:00.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the validation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
