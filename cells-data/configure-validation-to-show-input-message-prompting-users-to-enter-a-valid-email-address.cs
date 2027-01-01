using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsDataValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Define the cell area to which the validation applies (A1)
                CellArea area = new CellArea
                {
                    StartRow = 0,
                    StartColumn = 0,
                    EndRow = 0,
                    EndColumn = 0
                };

                // Add a validation object for the defined area
                int validationIndex = sheet.Validations.Add(area);
                Validation validation = sheet.Validations[validationIndex];

                // Set validation type to Custom and define the formula for email validation
                validation.Type = ValidationType.Custom;
                validation.Formula1 = "AND(ISNUMBER(FIND(\"@\",A1)), ISNUMBER(FIND(\".\",A1,FIND(\"@\",A1)+1)))";

                // Configure the input message shown when the cell is selected
                validation.InputTitle = "Email Input";
                validation.InputMessage = "Please enter a valid email address (e.g., user@example.com).";

                // Configure the error message shown when validation fails
                validation.ErrorTitle = "Invalid Email";
                validation.ErrorMessage = "The value entered is not a valid email address. Please correct it.";

                // Prepare output path
                string outputPath = "EmailValidationDemo.xlsx";
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));

                // Ensure the output directory exists
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Select cell A1 to see the input message and try entering an invalid email to see the error message.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}