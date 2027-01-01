// Title: How to rename an Excel worksheet and recalculate dependent formulas using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# rename worksheet and update formulas automatically | C# calculate formulas after changing sheet name with Aspose.Cells | Refresh Excel formula references after worksheet rename using Workbook.CalculateFormula | Update SUM formula that points to a renamed sheet in Aspose.Cells .NET | Recalculate all formulas after worksheet name change in Aspose.Cells example
// Tags: worksheet rename formula recalculation Aspose.Cells | Workbook.CalculateFormula after sheet rename | update formula references C# Aspose.Cells | Excel sheet name change recalc Aspose.Cells | SUM formula referencing renamed worksheet .NET

using System;
using Aspose.Cells;

namespace WorksheetRenameAndRecalculate
{
    // The example creates a workbook, renames the first worksheet, adds a SUM formula on a second sheet that references the renamed sheet, runs Workbook.CalculateFormula before and after the rename to refresh the reference, prints the updated formula and its calculated value, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the default first worksheet and rename it to "Data"
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate some sample data in "Data" sheet (A1:A5)
                for (int i = 0; i < 5; i++)
                {
                    dataSheet.Cells[i, 0].PutValue(i + 1); // Values 1,2,3,4,5
                }

                // Add a second worksheet named "Summary"
                int summaryIndex = workbook.Worksheets.Add();
                Worksheet summarySheet = workbook.Worksheets[summaryIndex];
                summarySheet.Name = "Summary";

                // In "Summary" sheet, place a formula that references the "Data" sheet
                // Formula: =SUM(Data!A1:A5)
                summarySheet.Cells["A1"].Formula = "=SUM(Data!A1:A5)";

                // Calculate formulas before renaming to show initial result
                workbook.CalculateFormula();
                Console.WriteLine("Before renaming:");
                Console.WriteLine($"Formula in Summary!A1: {summarySheet.Cells["A1"].Formula}");
                Console.WriteLine($"Calculated value: {summarySheet.Cells["A1"].StringValue}");

                // Rename the "Data" worksheet to "DataRenamed"
                dataSheet.Name = "DataRenamed";

                // After renaming, the existing formula still points to the old name.
                // Recalculate all formulas so that references are updated.
                workbook.CalculateFormula();

                // Output the formula text after recalculation (Aspose.Cells updates the reference automatically)
                Console.WriteLine("\nAfter renaming and recalculation:");
                Console.WriteLine($"Formula in Summary!A1: {summarySheet.Cells["A1"].Formula}");
                Console.WriteLine($"Calculated value: {summarySheet.Cells["A1"].StringValue}");

                // Save the workbook to verify the result (optional)
                string outputPath = "WorksheetRenameAndRecalculate.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
