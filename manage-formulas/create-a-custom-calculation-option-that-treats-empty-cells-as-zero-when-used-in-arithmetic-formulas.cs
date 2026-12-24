using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // ------------------------------------------------------------
            // Populate some data – note that cell B2 will be left empty
            // ------------------------------------------------------------
            cells["A1"].PutValue(10);   // A1 = 10
            cells["A2"].PutValue(20);   // A2 = 20
            // B1 and B2 are intentionally left empty

            // ------------------------------------------------------------
            // Add formulas that involve empty cells
            // ------------------------------------------------------------
            cells["C1"].Formula = "=A1+B1";                 // B1 empty -> 10 + 0 = 10
            cells["C2"].Formula = "=A2-B2";                 // B2 empty -> 20 - 0 = 20
            cells["C3"].Formula = "=A1*B1";                 // B1 empty -> 10 * 0 = 0
            cells["C4"].Formula = "=IF(B1=0,0,A1/B1)";      // B1 empty -> treated as 0, result 0

            // ------------------------------------------------------------
            // Force calculation of all formulas
            // ------------------------------------------------------------
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // Output the results to the console
            // ------------------------------------------------------------
            Console.WriteLine("Formula results with empty cells treated as zero:");
            Console.WriteLine($"C1 (A1+B1) = {cells["C1"].StringValue}");
            Console.WriteLine($"C2 (A2-B2) = {cells["C2"].StringValue}");
            Console.WriteLine($"C3 (A1*B1) = {cells["C3"].StringValue}");
            Console.WriteLine($"C4 (IF(B1=0,0,A1/B1)) = {cells["C4"].StringValue}");

            // ------------------------------------------------------------
            // Save the workbook for visual verification (optional)
            // ------------------------------------------------------------
            string outPath = "CustomCalc_EmptyAsZero.xlsx";
            workbook.Save(outPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}