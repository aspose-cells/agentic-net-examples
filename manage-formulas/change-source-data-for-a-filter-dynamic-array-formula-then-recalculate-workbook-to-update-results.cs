// Title: How to modify the source range of a FILTER dynamic‑array formula and refresh its spill results with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# update FILTER formula source range and recalculate spill | Refresh dynamic array formulas after adding rows in a worksheet using Aspose.Cells | Programmatically change FILTER array reference and rebuild spill range in .NET | Recalculate workbook to reflect modified FILTER criteria with Aspose.Cells | How to use RefreshDynamicArrayFormulas after editing source data in C#
// Tags: modify FILTER formula source range Aspose.Cells | refresh dynamic array formulas Aspose.Cells | recalculate workbook after source data change C# | setdynamicarrayformula with new range Aspose.Cells | dynamic array spill range update .NET

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The example creates a workbook, fills a source table, inserts a FILTER dynamic‑array formula, calculates to generate the initial spill, then changes a row, adds a new row, updates the formula to reference the expanded range, calls RefreshDynamicArrayFormulas(true) and CalculateFormula() to rebuild the spill, prints the updated results, and saves the workbook.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Populate source data that will be used by the FILTER formula
            // -----------------------------------------------------------------
            // Header
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Amount");

            // Data rows (initial range A2:B5)
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("A");
            sheet.Cells["B4"].PutValue(30);
            sheet.Cells["A5"].PutValue("B");
            sheet.Cells["B5"].PutValue(40);

            // -----------------------------------------------------------------
            // 3. Insert a FILTER dynamic‑array formula
            //    =FILTER(A2:B5, A2:A5="A")
            // -----------------------------------------------------------------
            FormulaParseOptions parseOptions = new FormulaParseOptions();
            sheet.Cells["D1"].SetDynamicArrayFormula(
                "=FILTER(A2:B5, A2:A5=\"A\")",
                parseOptions,
                true); // true = treat as dynamic array

            // Calculate the workbook so the spill range is generated
            workbook.CalculateFormula();

            Console.WriteLine("=== Initial FILTER result (spill range D1#) ===");
            PrintSpillRange(sheet, "D1");

            // -----------------------------------------------------------------
            // 4. Change the source data
            //    - Modify an existing row
            //    - Add a new row
            //    - Update the formula to reference the expanded range
            // -----------------------------------------------------------------
            // Change row 4 from Category "A" to "B" and adjust amount
            sheet.Cells["A4"].PutValue("B");
            sheet.Cells["B4"].PutValue(35);

            // Add a new row (row 6) that should be included in the filter
            sheet.Cells["A6"].PutValue("A");
            sheet.Cells["B6"].PutValue(50);

            // Update the FILTER formula to include the new row (A2:B6)
            sheet.Cells["D1"].Formula = "=FILTER(A2:B6, A2:A6=\"A\")";

            // -----------------------------------------------------------------
            // 5. Refresh dynamic‑array formulas so the spill range is rebuilt
            // -----------------------------------------------------------------
            workbook.RefreshDynamicArrayFormulas(true); // recalculate and update spill

            // Re‑calculate any other regular formulas
            workbook.CalculateFormula();

            Console.WriteLine("\n=== After source change & refresh (spill range D1#) ===");
            PrintSpillRange(sheet, "D1");

            // -----------------------------------------------------------------
            // 6. Save the workbook
            // -----------------------------------------------------------------
            const string outputPath = "FilterDynamicArrayDemo.xlsx";

            // Ensure the directory exists before saving
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    // Prints the contents of the spill range that starts at the given top‑left address
    static void PrintSpillRange(Worksheet sheet, string topLeftAddress)
    {
        try
        {
            // Build the spill reference (e.g., "D1#")
            string spillRef = topLeftAddress + "#";

            // Create a Range object for the spill area using the alias to avoid ambiguity
            AsposeRange spillRange = sheet.Cells.CreateRange(spillRef);

            int rows = spillRange.RowCount;
            int cols = spillRange.ColumnCount;

            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    Cell cell = spillRange[r, c];
                    // Use StringValue to avoid formatting issues
                    Console.Write(cell.StringValue + "\t");
                }
                Console.WriteLine();
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error printing spill range: {ex.Message}");
        }
    }
}
