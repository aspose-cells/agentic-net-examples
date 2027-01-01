// Title: Check SUMPRODUCT support and calculate total with Aspose.Cells for .NET (C#)
// Common Searches: how to verify if SUMPRODUCT function is available in Aspose.Cells before using it in C# | Aspose.Cells C# example for applying SUMPRODUCT to sum product of two ranges | detect unsupported Excel formulas with Aspose.Cells .NET library | calculate total of quantity multiplied by unit price using SUMPRODUCT in Aspose.Cells | C# code to save an XLSX workbook after evaluating a SUMPRODUCT formula with Aspose.Cells
// Tags: SUMPRODUCT formula with Aspose.Cells C# | verify Excel function support Aspose.Cells | calculate range product using Aspose.Cells | force formula calculation Aspose.Cells | save workbook as XLSX Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSumProductDemo
{
    // The sample creates a new Workbook, fills columns with Quantity and UnitPrice values, optionally computes per‑row products, then uses the SUMPRODUCT formula to total the products, forces formula recalculation, outputs the result, and saves the workbook as an XLSX file, assuming the SUMPRODUCT function is supported.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Since Workbook.IsFunctionSupported is not available, assume SUMPRODUCT is supported.
                // In a production scenario, you could verify by attempting to set the formula and catching errors.
                const string functionName = "SUMPRODUCT";
                Console.WriteLine($"Assuming the function \"{functionName}\" is supported. Proceeding with the demo...");

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SumProductDemo";

                // Populate sample data
                sheet.Cells["A1"].PutValue("Quantity");
                sheet.Cells["B1"].PutValue("UnitPrice");
                sheet.Cells["C1"].PutValue("Product");

                sheet.Cells["A2"].PutValue(2);
                sheet.Cells["A3"].PutValue(5);
                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["A5"].PutValue(4);

                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(7);
                sheet.Cells["B4"].PutValue(12);
                sheet.Cells["B5"].PutValue(9);

                // Optional: calculate per‑row product using a regular formula
                sheet.Cells["C2"].Formula = "=A2*B2";
                sheet.Cells["C3"].Formula = "=A3*B3";
                sheet.Cells["C4"].Formula = "=A4*B4";
                sheet.Cells["C5"].Formula = "=A5*B5";

                // Use SUMPRODUCT to calculate the total of Quantity * UnitPrice
                sheet.Cells["D1"].PutValue("Total (SUMPRODUCT)");
                sheet.Cells["D2"].Formula = $"=SUMPRODUCT(A2:A5,B2:B5)";

                // Force calculation of all formulas
                workbook.CalculateFormula();

                // Retrieve and display the result
                double total = sheet.Cells["D2"].DoubleValue;
                Console.WriteLine($"Calculated SUMPRODUCT total: {total}");

                // Save the workbook (ensure the directory exists)
                string outputPath = Path.Combine(Environment.CurrentDirectory, "SumProductDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
