// Title: How to set a named range's RefersTo formula and use it in calculations with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set RefersTo property for a named range using a formula | Create and reference a named range in a SUM formula with Aspose.Cells .NET | Define a single‑cell named range via RefersTo in Aspose.Cells C# example | Combine multiple named ranges in a complex formula using Aspose.Cells | Save an Excel workbook that contains programmatically created named ranges with Aspose.Cells
// Tags: Aspose.Cells set RefersTo named range | C# define named range with Excel formula | Aspose.Cells use named range in SUM | Aspose.Cells create single cell named range | Aspose.Cells save workbook with named ranges

using System;
using Aspose.Cells;

namespace NamedRangeRefersToDemo
{
    // The sample creates an in‑memory workbook, adds a named range "MyRange" whose RefersTo is set to "=Sheet1!$A$1:$A$3", uses it in a SUM formula, defines a second named range "SingleCell" pointing to A2, combines both ranges in another formula, recalculates the workbook, and saves the file as NamedRangeRefersToDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (in-memory)
                Workbook workbook = new Workbook();

                // Access the first worksheet (default name is "Sheet1")
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data in column A
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);

                // ------------------------------------------------------------
                // Step 1: Create a named range called "MyRange"
                // ------------------------------------------------------------
                // Add a new name to the workbook's Names collection.
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name myRangeName = workbook.Worksheets.Names[nameIndex];

                // Set the RefersTo property for the named range.
                // The formula must start with an equal sign.
                myRangeName.RefersTo = "=Sheet1!$A$1:$A$3";

                // Verify that the RefersTo property was set correctly.
                Console.WriteLine($"Named range \"{myRangeName.Text}\" refers to: {myRangeName.RefersTo}");

                // ------------------------------------------------------------
                // Step 2: Use the named range in a formula
                // ------------------------------------------------------------
                // Place a formula that sums the values of the named range.
                worksheet.Cells["B1"].Formula = "=SUM(MyRange)";

                // Calculate all formulas in the workbook.
                workbook.CalculateFormula();

                // Retrieve and display the calculated result.
                Console.WriteLine($"Result of SUM(MyRange) in B1: {worksheet.Cells["B1"].Value}");

                // ------------------------------------------------------------
                // Step 3: Advanced calculation – create a second named range
                // ------------------------------------------------------------
                // Create another named range that references a single cell.
                int secondNameIdx = workbook.Worksheets.Names.Add("SingleCell");
                Name singleCellName = workbook.Worksheets.Names[secondNameIdx];
                singleCellName.RefersTo = "=Sheet1!$A$2";

                // Use both named ranges in a more complex formula.
                worksheet.Cells["B2"].Formula = "=SUM(MyRange) + SingleCell";

                // Recalculate formulas.
                workbook.CalculateFormula();

                Console.WriteLine($"Result of SUM(MyRange) + SingleCell in B2: {worksheet.Cells["B2"].Value}");

                // ------------------------------------------------------------
                // Step 4: Save the workbook to verify the named ranges persist
                // ------------------------------------------------------------
                string outputPath = "NamedRangeRefersToDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors; do not hide failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
