using System;
using Aspose.Cells;

namespace AsposeCellsCalculateAllFormulas
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);

                // Add a formula that sums the three numbers
                worksheet.Cells["B1"].Formula = "=SUM(A1:A3)";

                // Add another formula that uses the result of the first formula
                worksheet.Cells["C1"].Formula = "=B1 * 2";

                // Add a date formula for demonstration
                worksheet.Cells["D1"].Formula = "=TODAY()";

                // Add a text concatenation formula
                worksheet.Cells["E1"].PutValue("Result:");
                worksheet.Cells["F1"].Formula = "=CONCATENATE(E1, \" \", B1)";

                // Calculate all formulas using the default calculation settings
                // This method processes every formula in the workbook.
                workbook.CalculateFormula();

                // Output the calculated values to the console
                Console.WriteLine("Calculated Values:");
                Console.WriteLine($"B1 (SUM): {worksheet.Cells["B1"].StringValue}");
                Console.WriteLine($"C1 (B1*2): {worksheet.Cells["C1"].StringValue}");
                Console.WriteLine($"D1 (TODAY): {worksheet.Cells["D1"].StringValue}");
                Console.WriteLine($"F1 (CONCATENATE): {worksheet.Cells["F1"].StringValue}");

                // Save the workbook to verify the results in an Excel file
                string outputPath = "CalculatedWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred while calculating formulas:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}