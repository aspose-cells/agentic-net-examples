// Title: Check that cross‑worksheet formulas stay unchanged after deleting a column with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# keep external sheet formulas unchanged when deleting a column | verify formula reference stability after column removal in Aspose.Cells .NET | does deleting column A in one worksheet affect formulas in another worksheet using Aspose.Cells | how to test formula integrity across worksheets after column deletion in C# Aspose.Cells | Aspose.Cells example to ensure cross‑sheet formulas are not updated on column delete
// Tags: cross-sheet formula stability Aspose.Cells | delete column without affecting external references .NET | C# verify formula unchanged after column deletion | preserve linked formulas Aspose.Cells | column removal impact on external references .NET

using System;
using Aspose.Cells;

namespace VerifyFormulaStabilityAfterColumnDeletion
{
    // Creates a workbook with two worksheets, sets a value in Sheet1!A1, adds a formula in Sheet2!B1 that references Sheet1!A1, deletes column A from Sheet1, then compares the original and post‑deletion formula texts to confirm they are identical, and finally saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with two worksheets.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                // Add a second worksheet.
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sheet2";

                // ------------------------------------------------------------
                // 2. Populate Sheet1 with a value in cell A1.
                // ------------------------------------------------------------
                sheet1.Cells["A1"].PutValue(10); // Example numeric value.

                // ------------------------------------------------------------
                // 3. In Sheet2, create a formula that references Sheet1!A1.
                // ------------------------------------------------------------
                // Formula: =Sheet1!A1*2
                Cell formulaCell = sheet2.Cells["B1"];
                formulaCell.Formula = "=Sheet1!A1*2";

                // Store the original formula text for later comparison.
                string originalFormula = formulaCell.Formula;
                Console.WriteLine($"Original formula in Sheet2!B1: {originalFormula}");

                // ------------------------------------------------------------
                // 4. Delete the default first column (column A) from Sheet1.
                // ------------------------------------------------------------
                // DeleteColumn takes zero‑based column index. Deleting column A.
                sheet1.Cells.DeleteColumn(0);
                Console.WriteLine("Deleted column A from Sheet1.");

                // ------------------------------------------------------------
                // 5. Retrieve the formula from Sheet2 after the column deletion.
                // ------------------------------------------------------------
                string postDeletionFormula = formulaCell.Formula;
                Console.WriteLine($"Formula in Sheet2!B1 after deletion: {postDeletionFormula}");

                // ------------------------------------------------------------
                // 6. Verify that the formula has NOT changed.
                // ------------------------------------------------------------
                if (originalFormula.Equals(postDeletionFormula, StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("SUCCESS: Formula in other worksheet remained unchanged after column deletion.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Formula was altered after column deletion.");
                    Console.WriteLine($"Expected: {originalFormula}");
                    Console.WriteLine($"Actual  : {postDeletionFormula}");
                }

                // ------------------------------------------------------------
                // 7. (Optional) Save the workbook for manual inspection.
                // ------------------------------------------------------------
                string outputPath = "FormulaStabilityDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" for manual verification.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during execution:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
