// Title: Create an Excel .xlsx file with product pricing and a conditional discount amount column using Aspose.Cells IF formula in C#
// Common Searches: how to add an IF formula in Aspose.Cells C# to show discount amount only when discount percentage is greater than zero | Aspose.Cells example for conditional discount column with percentage and currency formatting in .NET | C# code to generate Excel workbook with product list, price, discount % and calculate discount amount using IF | using Aspose.Cells to format cells as percentage and currency and evaluate formulas in C# | save workbook with conditional formulas using Aspose.Cells CalculateFormula method in C#
// Tags: Aspose.Cells IF formula conditional column | C# generate Excel .xlsx with discount calculation | percentage number format Aspose.Cells | currency number format Aspose.Cells | Workbook.CalculateFormula usage C#

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, writes product names, prices, and discount percentages, formats the discount column as a percentage, inserts an IF formula in the discount amount column to compute price × discount only when the discount is greater than zero, applies currency formatting to the result, evaluates all formulas, and saves the file as DiscountDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Write headers
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");
            cells["C1"].PutValue("Discount %");
            cells["D1"].PutValue("Discount Amount");

            // Sample data
            string[] products = { "Apple", "Banana", "Cherry", "Date" };
            double[] prices = { 1.0, 0.5, 2.0, 3.0 };
            double[] discounts = { 0.0, 0.1, 0.0, 0.2 }; // decimal representation (e.g., 0.1 = 10%)

            for (int i = 0; i < products.Length; i++)
            {
                int row = i + 2; // Excel rows are 1‑based; header is row 1

                // Fill product name, price and discount percentage
                cells[row, 0].PutValue(products[i]); // Column A
                cells[row, 1].PutValue(prices[i]);  // Column B
                cells[row, 2].PutValue(discounts[i]); // Column C

                // Format column C as percentage (0.00%)
                Style percentStyle = cells[row, 2].GetStyle();
                percentStyle.Number = 10; // NumberType 10 = Percentage with two decimals
                cells[row, 2].SetStyle(percentStyle);

                // Use IF formula to display discount amount only when discount > 0
                // Formula: =IF(C2>0, B2*C2, "")
                cells[row, 3].Formula = $"=IF(C{row}>0, B{row}*C{row}, \"\")";

                // Format column D as currency
                Style currencyStyle = cells[row, 3].GetStyle();
                currencyStyle.Number = 5; // NumberType 5 = Currency
                cells[row, 3].SetStyle(currencyStyle);
            }

            // Evaluate all formulas
            workbook.CalculateFormula();

            // Save the workbook to the current directory
            string outputPath = Path.Combine(Environment.CurrentDirectory, "DiscountDemo.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
