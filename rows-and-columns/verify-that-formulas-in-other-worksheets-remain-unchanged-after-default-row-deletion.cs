// Title: Ensure a cross‑sheet formula stays unchanged after deleting a row with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# keep external worksheet formula unchanged when deleting rows | verify that a formula referencing another sheet is not altered after DeleteRows in Aspose.Cells | how to test formula stability after row removal using Aspose.Cells for .NET | Aspose.Cells DeleteRows does not modify linked cell references in other worksheets | C# compare formula text before and after row deletion with Aspose.Cells
// Tags: Aspose.Cells DeleteRows cross‑sheet formula stability | C# verify formula reference after row deletion | cross‑worksheet formula integrity Aspose.Cells | row deletion without updating external references Aspose.Cells | save workbook as Xlsx after modification Aspose.Cells

using System;
using Aspose.Cells;

namespace VerifyFormulaStability
{
    // The example creates a workbook with two worksheets, sets a value in Sheet1!A2 and a formula "=Sheet1!A2" in Sheet2!B1, deletes the second row from Sheet1 using the default DeleteRows method, then checks that the formula text in Sheet2 remains unchanged, and finally saves the workbook as FormulaStabilityResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -------------------------------------------------------------
                // 1. Create a workbook with two worksheets and a cross‑sheet formula
                // -------------------------------------------------------------
                Workbook workbook = new Workbook(); // default workbook with one sheet (Sheet1)

                // Rename the default sheet for clarity
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                // Add a second worksheet
                int sheet2Index = workbook.Worksheets.Add(); // add a new blank sheet
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sheet2";

                // Populate Sheet1 with some data
                sheet1.Cells["A1"].PutValue("Value");
                sheet1.Cells["A2"].PutValue(10);   // Row 2 (index 1)
                sheet1.Cells["A3"].PutValue(20);   // Row 3 (index 2)

                // In Sheet2 place a formula that references Sheet1!A2
                Cell formulaCell = sheet2.Cells["B1"];
                formulaCell.Formula = "=Sheet1!A2";

                // Store the original formula text for later comparison
                string originalFormula = formulaCell.Formula;
                Console.WriteLine($"Original formula in Sheet2!B1: {originalFormula}");

                // -------------------------------------------------------------
                // 2. Delete the second row (row index 1) from Sheet1 using default API
                // -------------------------------------------------------------
                // DeleteRows(rowIndex, totalRows) – rowIndex is zero‑based
                sheet1.Cells.DeleteRows(1, 1); // Deletes the row that originally contained 10

                // -------------------------------------------------------------
                // 3. Verify that the formula in Sheet2 has NOT changed
                // -------------------------------------------------------------
                string afterDeletionFormula = formulaCell.Formula;
                Console.WriteLine($"Formula after row deletion in Sheet2!B1: {afterDeletionFormula}");

                bool isUnchanged = string.Equals(originalFormula, afterDeletionFormula, StringComparison.Ordinal);
                Console.WriteLine($"Formula unchanged after row deletion: {isUnchanged}");

                // -------------------------------------------------------------
                // 4. Save the workbook for manual inspection (optional)
                // -------------------------------------------------------------
                string outputPath = "FormulaStabilityResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
