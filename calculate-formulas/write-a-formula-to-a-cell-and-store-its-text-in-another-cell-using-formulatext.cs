// Title: Write a SUM formula to a cell and store its formula text in another cell using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set SUM formula in A1 and get its text | How to read a cell's formula as text and copy it to another cell with Aspose.Cells | Copy formula string from one cell to a different cell using Aspose.Cells for .NET | Calculate all formulas in a workbook and save as XLSX with C# Aspose.Cells | Retrieve formula property of a cell in Aspose.Cells example code
// Tags: apply SUM function to cell Aspose.Cells C# | read cell formula string Aspose.Cells | copy formula text to another cell Aspose.Cells | evaluate workbook formulas Aspose.Cells | export workbook to XLSX Aspose.Cells

using System;
using Aspose.Cells;

namespace FormulaTextDemo
{
    // The example creates a new workbook, inserts numeric values in B1:B3, assigns a SUM formula to A1, reads the exact formula string via the Formula property, writes that string into C1, calculates all formulas so A1 shows the result, prints the outcomes, and saves the file as FormulaTextDemo.xlsx.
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

                // Populate some sample numeric data in column B (B1:B3)
                cells["B1"].PutValue(10);
                cells["B2"].PutValue(20);
                cells["B3"].PutValue(30);

                // Write a formula to cell A1 that sums the values in B1:B3
                // The formula string must start with an equal sign and use commas as delimiters
                string sumFormula = "=SUM(B1,B2,B3)";
                cells["A1"].Formula = sumFormula;

                // Retrieve the formula text from the cell.
                // In Aspose.Cells the Formula property returns the exact formula string.
                // If a dedicated FormulaText property existed, it would be used here.
                string formulaText = cells["A1"].Formula;

                // Store the retrieved formula text in another cell (C1)
                cells["C1"].PutValue(formulaText);

                // Calculate all formulas in the workbook so that A1 shows the result
                workbook.CalculateFormula();

                // Output the results to the console for verification
                Console.WriteLine("Cell A1 (Formula Result): " + cells["A1"].StringValue);
                Console.WriteLine("Cell A1 (Formula Text) : " + cells["A1"].Formula);
                Console.WriteLine("Cell C1 (Stored Formula Text): " + cells["C1"].StringValue);

                // Save the workbook to a file
                string outputPath = "FormulaTextDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
