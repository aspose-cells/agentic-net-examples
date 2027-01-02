using System;
using Aspose.Cells;

namespace AsposeCellsArrayFormulaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data in two columns (A and B) for rows 2..6
                // Row 1 will contain headers
                cells["A1"].PutValue("Quantity");
                cells["B1"].PutValue("Price");

                // Sample data
                int[,] data = new int[,]
                {
                    { 2, 10 },
                    { 5, 12 },
                    { 3, 8 },
                    { 7, 15 },
                    { 4, 9 }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].PutValue(data[i, 0]); // Quantity
                    cells[$"B{row}"].PutValue(data[i, 1]); // Price
                }

                // ------------------------------------------------------------
                // Set an array formula that calculates the total revenue:
                //   =SUM(A2:A6 * B2:B6)
                // ------------------------------------------------------------
                // The formula string for Aspose.Cells must be in English function names
                // regardless of the locale of the workbook.
                string arrayFormula = "=SUM(A2:A6*B2:B6)";

                // Place the array formula in cell C2.
                // Using the Formula property; Aspose.Cells evaluates it correctly.
                cells["C2"].Formula = arrayFormula;

                // Force calculation of all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve and display the result
                double totalRevenue = cells["C2"].DoubleValue;
                Console.WriteLine("Total Revenue (calculated via array formula): " + totalRevenue);

                // For verification, compute the same total using ordinary C# code
                double manualTotal = 0;
                for (int i = 2; i <= 6; i++)
                {
                    double qty = cells[$"A{i}"].DoubleValue;
                    double price = cells[$"B{i}"].DoubleValue;
                    manualTotal += qty * price;
                }
                Console.WriteLine("Total Revenue (manual calculation): " + manualTotal);

                // Save the workbook to a file so you can inspect the result in Excel or other viewers
                string outputPath = "ArrayFormulaDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}