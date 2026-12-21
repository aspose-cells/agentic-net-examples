// Title: Add list data validation to a cell and recalculate dependent IF formulas using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# apply list validation to a cell and calculate formula | C# Workbook.CalculateFormula after setting data validation in Aspose.Cells | How to evaluate IF formula that references a validated cell with Aspose.Cells | Saving workbook after data validation and formula calculation in Aspose.Cells .NET | Example of using ValidationCollection and CalculateFormula in Aspose.Cells C#
// Tags: list data validation with Aspose.Cells C# | Workbook.CalculateFormula usage Aspose.Cells | IF formula referencing validated cell Aspose.Cells | save workbook as Xlsx after formula evaluation Aspose.Cells | validation collection add example Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsDataValidationDemo
{
    // The sample creates a new workbook, adds a list‑type data validation to cell A2, sets an IF formula in B2 that depends on the validated value, calls Workbook.CalculateFormula to evaluate the formula, outputs the results, and saves the file as DataValidationAndFormulaResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Add sample data and a dependent formula
                // ------------------------------------------------------------
                // Header
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Score");

                // Apply data validation (list) to cell A2
                ValidationCollection validations = worksheet.Validations;

                // Add a new validation entry (no overload with parameters in this version)
                int validationIndex = validations.Add();
                Validation validation = validations[validationIndex];
                validation.Type = ValidationType.List;                     // Set validation type
                validation.Formula1 = "\"High,Medium,Low\"";               // List values
                validation.ShowError = true;
                validation.ErrorTitle = "Invalid Category";
                validation.ErrorMessage = "Please select High, Medium, or Low from the drop‑down list.";
                // Input (prompt) message (title property not available in this version)
                validation.InputMessage = "Choose a category for the item.";

                // Set a valid value that satisfies the validation
                worksheet.Cells["A2"].PutValue("Medium");

                // Add a formula in B2 that depends on the value in A2
                // If Category is "High" => 100, "Medium" => 50, else => 10
                worksheet.Cells["B2"].Formula = @"=IF(A2=""High"",100,IF(A2=""Medium"",50,10))";

                // ------------------------------------------------------------
                // 2. Calculate all formulas after data validation is applied
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 3. Output the result to the console
                // ------------------------------------------------------------
                Console.WriteLine("Data Validation applied to A2 with value: " + worksheet.Cells["A2"].StringValue);
                Console.WriteLine("Calculated formula result in B2: " + worksheet.Cells["B2"].StringValue);

                // ------------------------------------------------------------
                // 4. Save the workbook to verify the result manually (optional)
                // ------------------------------------------------------------
                string outputPath = "DataValidationAndFormulaResult.xlsx";

                // Ensure the output directory exists (if a directory is specified)
                string dir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no hidden failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
