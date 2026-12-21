// Title: Unprotect an Excel worksheet and recalculate all formulas using Aspose.Cells Workbook.CalculateFormula in C#
// Common Searches: Aspose.Cells C# unprotect worksheet then recalculate all formulas | How to use Workbook.CalculateFormula after removing sheet protection with Aspose.Cells | C# code example for unprotecting a password‑protected Excel sheet and refreshing formulas | Recalculate formulas in a protected Excel file using Aspose.Cells .NET API | Unprotect Excel worksheet with password and trigger full calculation in Aspose.Cells
// Tags: unprotect worksheet Aspose.Cells C# | Workbook.CalculateFormula usage | recalculate all formulas Excel Aspose.Cells | password protected Excel sheet Aspose.Cells | save and reload protected workbook C# | load protected workbook and unprotect Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculateAfterUnprotect
{
    // The example creates a workbook, adds data and formulas, protects the first worksheet with a password, saves it, then loads the protected file, unprotects the sheet using the same password, calls Workbook.CalculateFormula to recompute every formula, saves the updated workbook, and prints the calculated cell values to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the sample files
            string protectedFile = Path.Combine(Environment.CurrentDirectory, "protected.xlsx");
            string resultFile = Path.Combine(Environment.CurrentDirectory, "unprotected_calculated.xlsx");

            // Password used for protecting the worksheet
            const string password = "Secret123";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook, add data, a formula and protect it
                // ------------------------------------------------------------
                Workbook wbCreate = new Workbook();
                Worksheet ws = wbCreate.Worksheets[0];

                // Populate some data
                ws.Cells["A1"].PutValue("Quantity");
                ws.Cells["B1"].PutValue("Unit Price");
                ws.Cells["A2"].PutValue(5);
                ws.Cells["B2"].PutValue(12.5);
                ws.Cells["A3"].PutValue(3);
                ws.Cells["B3"].PutValue(7.8);

                // Formulas
                ws.Cells["C2"].Formula = "=A2*B2";
                ws.Cells["C3"].Formula = "=A3*B3";
                ws.Cells["C4"].Formula = "=SUM(C2:C3)"; // Grand total

                // Protect the worksheet with all protection types and a password
                ws.Protect(ProtectionType.All, password, null);

                // Ensure the output directory exists
                string protectedDir = Path.GetDirectoryName(protectedFile);
                if (!string.IsNullOrEmpty(protectedDir))
                {
                    Directory.CreateDirectory(protectedDir);
                }

                // Save the protected workbook
                wbCreate.Save(protectedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Protected workbook saved to: {protectedFile}");

                // ------------------------------------------------------------
                // 2. Load the protected workbook, unprotect the worksheet,
                //    then recalculate all formulas
                // ------------------------------------------------------------
                if (!File.Exists(protectedFile))
                    throw new FileNotFoundException("Protected workbook not found.", protectedFile);

                Workbook wb = new Workbook(protectedFile);
                Worksheet protectedSheet = wb.Worksheets[0];

                // Unprotect the worksheet using the same password
                protectedSheet.Unprotect(password);
                Console.WriteLine("Worksheet successfully unprotected.");

                // Re‑enable full calculation of all cells
                wb.CalculateFormula();
                Console.WriteLine("All formulas have been recalculated.");

                // Ensure the result directory exists
                string resultDir = Path.GetDirectoryName(resultFile);
                if (!string.IsNullOrEmpty(resultDir))
                {
                    Directory.CreateDirectory(resultDir);
                }

                // Save the resulting workbook
                wb.Save(resultFile, SaveFormat.Xlsx);
                Console.WriteLine($"Resulting workbook saved to: {resultFile}");

                // ------------------------------------------------------------
                // 3. Output the calculated values to the console
                // ------------------------------------------------------------
                Console.WriteLine("\nCalculated cell values:");
                Console.WriteLine($"C2 (A2*B2) = {protectedSheet.Cells["C2"].StringValue}");
                Console.WriteLine($"C3 (A3*B3) = {protectedSheet.Cells["C3"].StringValue}");
                Console.WriteLine($"C4 (Grand Total) = {protectedSheet.Cells["C4"].StringValue}");
            }
            catch (Exception ex)
            {
                // Any exception will be printed – we never hide failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
