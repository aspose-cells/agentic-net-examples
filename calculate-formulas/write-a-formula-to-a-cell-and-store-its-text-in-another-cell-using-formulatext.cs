using System;
using Aspose.Cells;

namespace AsposeCellsFormulaTextDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define the cells we will work with
                // A1 will contain numeric values
                // B1 will contain a formula that sums A1:A3
                // C1 will store the textual representation of the formula in B1

                // Populate some sample data in A1:A3
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // Set a formula in B1 (e.g., sum of A1:A3)
                // The formula string must start with an equal sign and use commas as argument delimiters
                cells["B1"].Formula = "=SUM(A1:A3)";

                // Calculate all formulas in the workbook so that B1 gets its result
                workbook.CalculateFormula();

                // Retrieve the formula text from B1.
                // Aspose.Cells provides the Formula property which returns the exact formula string.
                // Some versions also expose a FormulaText property; if available, it can be used similarly.
                string formulaText = cells["B1"].Formula; // or cells["B1"].FormulaText if the property exists

                // Store the formula text in C1 as a plain string (not as a formula)
                cells["C1"].PutValue(formulaText);

                // Optionally, also store the calculated result of the formula in D1 for verification
                cells["D1"].PutValue(cells["B1"].Value);

                // Save the workbook to a file
                string outputPath = "FormulaTextDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Formula in B1: {formulaText}");
                Console.WriteLine($"Result of formula (B1): {cells["B1"].Value}");
                Console.WriteLine($"Formula text stored in C1: {cells["C1"].StringValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}