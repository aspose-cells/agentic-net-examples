using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculateAfterUnprotect
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output workbook (optional, for inspection)
                const string outputPath = "UnprotectedAndCalculated.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["A3"].PutValue(30);

                // Add a formula that sums the three numbers
                sheet.Cells["B1"].Formula = "=SUM(A1:A3)";

                // Protect the worksheet with a password
                const string password = "SecretPwd123";
                // The third parameter is the old password (empty for first-time protection)
                sheet.Protect(ProtectionType.All, password, string.Empty);
                Console.WriteLine("Worksheet protected.");

                // Unprotect the worksheet using the same password
                sheet.Unprotect(password);
                Console.WriteLine("Worksheet unprotected.");

                // Re‑enable full calculation of all cells after unprotecting
                workbook.CalculateFormula();

                // Retrieve and display the calculated result
                string result = sheet.Cells["B1"].StringValue;
                Console.WriteLine($"Calculated value in B1 after unprotecting: {result}");

                // Save the workbook so you can verify the result manually if needed
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}