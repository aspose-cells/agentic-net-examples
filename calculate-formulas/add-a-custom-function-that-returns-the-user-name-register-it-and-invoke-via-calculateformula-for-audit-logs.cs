using System;
using System.IO;
using Aspose.Cells;

namespace CustomFunctionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add a worksheet.
                // -----------------------------------------------------------------
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];
                var cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Put a formula that uses the built‑in USERNAME() function.
                //    (Aspose.Cells supports USERNAME() natively, so a custom engine
                //    is not required for this demonstration.)
                // -----------------------------------------------------------------
                cells["A1"].Formula = "=USERNAME()";

                // -----------------------------------------------------------------
                // 3. Verify that the workbook does not report a custom function
                //    (because USERNAME() is built‑in).
                // -----------------------------------------------------------------
                Console.WriteLine($"Workbook.HasCustomFunction before calculation: {workbook.HasCustomFunction}");
                Console.WriteLine($"Cell A1.HasCustomFunction: {cells["A1"].HasCustomFunction}");

                // -----------------------------------------------------------------
                // 4. Calculate formulas.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 5. Retrieve and display the result.
                // -----------------------------------------------------------------
                string userNameResult = cells["A1"].StringValue;
                Console.WriteLine($"Result of USERNAME() in A1: {userNameResult}");

                // -----------------------------------------------------------------
                // 6. Write an audit log entry into a custom document property.
                // -----------------------------------------------------------------
                workbook.BuiltInDocumentProperties.Title = "Audit Log";
                workbook.BuiltInDocumentProperties.Company = "MyCompany";
                workbook.CustomDocumentProperties.Add("AuditLog",
                    $"USERNAME() evaluated at {DateTime.UtcNow:u} -> {userNameResult}");

                // -----------------------------------------------------------------
                // 7. Save the workbook to verify everything persisted.
                // -----------------------------------------------------------------
                string outputPath = "CustomFunctionAuditDemo.xlsx";

                // Ensure the directory exists before saving.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath)) ?? ".";
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}