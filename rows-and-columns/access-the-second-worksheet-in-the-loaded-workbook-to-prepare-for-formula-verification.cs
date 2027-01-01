// Title: Access the second worksheet in an Aspose.Cells workbook and verify a SUM formula result using C#
// Common Searches: C# Aspose.Cells read calculated value of a formula from a specific worksheet | Aspose.Cells .NET retrieve formula result after workbook.CalculateFormula | How to select the second worksheet by index in Aspose.Cells and verify a SUM formula | Example of verifying cross‑sheet SUM calculation using Aspose.Cells C# | Saving a workbook after formula verification with Aspose.Cells .NET
// Tags: worksheet index access Aspose.Cells C# | calculate workbook formulas Aspose.Cells | read formula cell value Aspose.Cells | cross‑sheet SUM verification C# | save workbook as XLSX Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace FormulaVerificationDemo
{
    // The example creates a workbook with two worksheets, copies sample data, places a SUM formula on the second sheet that references the first sheet, calculates all formulas, accesses the second worksheet by its index, reads the calculated value of the formula cell, compares it to the expected total, outputs the verification result, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Optional: set license if you have one.
            // new Aspose.Cells.GridDesktop.License().SetLicense("Aspose.Cells.lic");

            // Create a new workbook with two worksheets.
            Workbook workbook = new Workbook();

            // First worksheet (index 0) – add some sample data.
            Worksheet sheet1 = workbook.Worksheets[0];
            sheet1.Name = "DataSheet";
            sheet1.Cells["A1"].PutValue("Quantity");
            sheet1.Cells["B1"].PutValue("Price");
            sheet1.Cells["A2"].PutValue(3);
            sheet1.Cells["B2"].PutValue(10.5);
            sheet1.Cells["A3"].PutValue(5);
            sheet1.Cells["B3"].PutValue(7.2);

            // Add a second worksheet (index 1) where we will place a formula.
            int secondSheetIndex = workbook.Worksheets.Add();
            Worksheet sheet2 = workbook.Worksheets[secondSheetIndex];
            sheet2.Name = "FormulaSheet";

            // Copy the data from the first sheet to the second sheet for demonstration.
            sheet2.Cells["A1"].PutValue("Total");
            sheet2.Cells["B1"].Formula = "=SUM(DataSheet!B2:B3)"; // Formula referencing first sheet.

            // Calculate all formulas in the workbook.
            workbook.CalculateFormula();

            // Access the second worksheet (index 1) as required by the task.
            Worksheet secondWorksheet = workbook.Worksheets[1]; // or workbook.Worksheets[secondSheetIndex]

            // Retrieve the calculated value of the formula cell.
            Cell formulaCell = secondWorksheet.Cells["B1"];
            double calculatedValue = formulaCell.DoubleValue;

            // Expected value: B2 (10.5) + B3 (7.2) = 17.7
            double expectedValue = 10.5 + 7.2;

            // Verify the formula result.
            bool isCorrect = Math.Abs(calculatedValue - expectedValue) < 0.0001;

            Console.WriteLine($"Accessed Worksheet: {secondWorksheet.Name}");
            Console.WriteLine($"Formula in B1: {formulaCell.Formula}");
            Console.WriteLine($"Calculated Value: {calculatedValue}");
            Console.WriteLine($"Expected Value: {expectedValue}");
            Console.WriteLine($"Verification Result: {(isCorrect ? "PASS" : "FAIL")}");

            // Save the workbook to demonstrate that everything works.
            string outputPath = Path.Combine(Environment.CurrentDirectory, "FormulaVerificationResult.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
    }
}
