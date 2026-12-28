using System;
using Aspose.Cells;

namespace AsposeCellsDivisionByZeroDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate a value in A1
                cells["A1"].PutValue(10);

                // Use IFERROR to treat division by zero as a blank cell
                cells["B1"].Formula = "=IFERROR(A1/0,\"\")";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve the displayed value of B1 after calculation
                string result = cells["B1"].StringValue; // Expected to be empty

                Console.WriteLine("Result of division by zero in B1 is displayed as: \"{0}\"", result);
                Console.WriteLine(string.IsNullOrEmpty(result)
                    ? "Division by zero correctly treated as a blank cell."
                    : "Unexpected result; error handling may not be configured correctly.");

                // Save the workbook to verify the behavior in the file as well
                string outputPath = "DivisionByZeroBlank.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}