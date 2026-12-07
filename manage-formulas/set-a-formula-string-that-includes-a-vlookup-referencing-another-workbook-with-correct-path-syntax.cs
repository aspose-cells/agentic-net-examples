// Title: Set an external VLOOKUP formula with correct workbook path syntax using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to reference another workbook in a VLOOKUP formula | C# set VLOOKUP formula with external Excel file path using Aspose.Cells | correct syntax for external workbook reference in Aspose.Cells VLOOKUP | escaping backslashes in external reference string for Aspose.Cells formula | calculate VLOOKUP result after assigning formula with external workbook in Aspose.Cells
// Tags: external workbook reference syntax Aspose.Cells | set VLOOKUP formula with file path C# | calculate external VLOOKUP result Aspose.Cells | escape backslashes in Excel formula C# | create lookup workbook for VLOOKUP Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsVlookupExternal
{
    // The example creates a lookup workbook (Lookup.xlsx) containing a key/value table, then builds a main workbook, inserts a VLOOKUP formula in cell B2 that references the external workbook using Excel‑compatible path syntax, calculates the formula, outputs the retrieved value, and saves both workbooks.
    class Program
    {
        static void Main(string[] args)
        {
            // Define paths for the main workbook and the external lookup workbook
            string currentDir = Directory.GetCurrentDirectory();
            string externalWorkbookPath = Path.Combine(currentDir, "Lookup.xlsx");
            string mainWorkbookPath = Path.Combine(currentDir, "MainWorkbook.xlsx");

            try
            {
                // ------------------------------------------------------------
                // Step 1: Create the external workbook that will be referenced
                // ------------------------------------------------------------
                Workbook externalWb = new Workbook();
                Worksheet extSheet = externalWb.Worksheets[0];
                extSheet.Name = "Sheet1";

                // Populate lookup table A1:B10
                // Column A: Keys, Column B: Values
                for (int i = 0; i < 10; i++)
                {
                    // Keys: Item1, Item2, ..., Item10
                    extSheet.Cells[i, 0].PutValue($"Item{i + 1}");
                    // Values: 10*i (just an example)
                    extSheet.Cells[i, 1].PutValue(10 * (i + 1));
                }

                // Save the external workbook to disk
                externalWb.Save(externalWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"External lookup workbook created at: {externalWorkbookPath}");

                // ------------------------------------------------------------
                // Step 2: Create the main workbook where the VLOOKUP will be set
                // ------------------------------------------------------------
                Workbook mainWb = new Workbook();
                Worksheet mainSheet = mainWb.Worksheets[0];
                mainSheet.Name = "MainSheet";

                // Put a lookup key in A2 (e.g., "Item5")
                mainSheet.Cells["A2"].PutValue("Item5");

                // Build the VLOOKUP formula string with correct external reference syntax
                // Excel expects the external reference in the form:
                // '[C:\full\path\Lookup.xlsx]Sheet1'!$A$1:$B$10
                // Note the single quotes around the whole reference and brackets around the file name.
                string escapedPath = externalWorkbookPath.Replace("\\", "\\\\"); // Escape backslashes for C# string
                string externalReference = $"'[${escapedPath}]Sheet1'!$A$1:$B$10";

                // However, Aspose.Cells expects the same syntax as Excel.
                // Build the final formula:
                string formula = $"=VLOOKUP(A2,'[{externalWorkbookPath}]Sheet1'!$A$1:$B$10,2,FALSE)";

                // Assign the formula to B2
                mainSheet.Cells["B2"].Formula = formula;

                // ------------------------------------------------------------
                // Step 3: Calculate formulas and output the result
                // ------------------------------------------------------------
                mainWb.CalculateFormula();

                // Retrieve the calculated value
                var result = mainSheet.Cells["B2"].Value;
                Console.WriteLine($"VLOOKUP result for key '{mainSheet.Cells["A2"].StringValue}' is: {result}");

                // Save the main workbook
                mainWb.Save(mainWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Main workbook saved at: {mainWorkbookPath}");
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
