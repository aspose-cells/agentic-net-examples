// Title: Create a spilling dynamic array formula and sum the spill range on another worksheet with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set dynamic array formula using SEQUENCE that spills to a range | How to reference a spilled dynamic array range with the # operator in a SUM formula across worksheets using Aspose.Cells | Refresh dynamic array formulas and then calculate dependent formulas in an Aspose.Cells workbook | Programmatically retrieve spilled values from a dynamic array formula with Aspose.Cells .NET | Save a workbook after applying a cross‑sheet SUM that uses a spilled array in Aspose.Cells
// Tags: set dynamic array formula SEQUENCE Aspose.Cells | use # operator for spilled array range Aspose.Cells | cross‑sheet SUM with spilled dynamic array Aspose.Cells | programmatic refresh of dynamic array formulas Aspose.Cells | calculate workbook formulas Aspose.Cells

using System;
using Aspose.Cells;

namespace DynamicArraySpillDemo
{
    // The example creates a new workbook, adds a "Data" worksheet, and sets a dynamic array formula "=SEQUENCE(5)" in cell A1, which spills into A1:A5. It then adds a "Summary" worksheet and places a SUM formula that references the entire spill range using the A1# syntax. After refreshing dynamic array formulas and calculating remaining formulas, the program outputs the spilled values and the SUM result, and finally saves the workbook as DynamicArraySpillDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook wb = new Workbook();

                // Access the first worksheet and rename it
                Worksheet dataSheet = wb.Worksheets[0];
                dataSheet.Name = "Data";

                // Set a dynamic array formula that spills vertically (SEQUENCE generates 1..5)
                // The formula is placed in A1 and will occupy A1:A5 after refresh
                dataSheet.Cells["A1"].SetDynamicArrayFormula(
                    "=SEQUENCE(5)",
                    new FormulaParseOptions(),
                    true);

                // Add a second worksheet for the summary
                Worksheet summarySheet = wb.Worksheets.Add("Summary");

                // Use a SUM formula that references the spill range from the first sheet using the # operator
                // The # after a cell address returns the entire spill range of a dynamic array formula
                summarySheet.Cells["A1"].Formula = $"=SUM({dataSheet.Name}!A1#)";

                // Refresh dynamic array formulas so the spill range is materialized
                // The boolean parameter indicates whether to calculate the formulas during refresh
                wb.RefreshDynamicArrayFormulas(true);

                // Calculate any remaining formulas (e.g., the SUM on the summary sheet)
                wb.CalculateFormula();

                // Output the spilled values from the Data sheet
                Console.WriteLine("Spilled values on Data sheet (A1:A5):");
                for (int row = 0; row < 5; row++)
                {
                    Cell cell = dataSheet.Cells[row, 0]; // Column A = index 0
                    Console.WriteLine($"A{row + 1}: {cell.Value}");
                }

                // Output the result of the SUM formula on the Summary sheet
                Console.WriteLine($"SUM result on Summary sheet A1: {summarySheet.Cells["A1"].Value}");

                // Save the workbook to a file
                string outputPath = "DynamicArraySpillDemo.xlsx";
                wb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
