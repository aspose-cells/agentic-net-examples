// Title: How to set Workbook.Settings.MaxRowsOfSharedFormula to 100 for larger shared formula blocks using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# set MaxRowsOfSharedFormula to 100 | increase shared formula row limit in Aspose.Cells workbook settings | shared formula exceeds default rows error Aspose.Cells .NET | create shared formula across more than 100 rows with Aspose.Cells | adjust maximum rows for shared formulas in Aspose.Cells C# example
// Tags: Workbook.Settings.MaxRowsOfSharedFormula property | configure shared formula maximum rows Aspose.Cells | handling large shared formula blocks .NET | C# workbook settings for shared formulas Aspose.Cells | example of increasing shared formula rows Aspose.Cells | shared formulas on multiple worksheets Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsSharedFormulaDemo
{
    // Demonstrates how to change Workbook.Settings.MaxRowsOfSharedFormula to 100 (and later to 1024) to allow a shared formula that spans more than the default 100 rows, creates the shared formula on two worksheets, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Set the maximum rows allowed for a shared formula block to 100
                workbook.Settings.MaxRowsOfSharedFormula = 100;
                Console.WriteLine("MaxRowsOfSharedFormula set to: " + workbook.Settings.MaxRowsOfSharedFormula);

                // Access the first worksheet
                Worksheet sheet1 = workbook.Worksheets[0];
                Cells cells1 = sheet1.Cells;

                // Create a shared formula that spans 101 rows (exceeds the limit)
                cells1["B1"].SetSharedFormula("=A1", 101, 1);
                Console.WriteLine("Shared formula created on Sheet1 spanning 101 rows.");

                // Verify the formula in the last cell of the shared block
                Console.WriteLine("Formula in B101 (Sheet1): " + cells1["B101"].Formula);

                // Increase the limit to a larger value
                workbook.Settings.MaxRowsOfSharedFormula = 1024;
                Console.WriteLine("MaxRowsOfSharedFormula increased to: " + workbook.Settings.MaxRowsOfSharedFormula);

                // Add a second worksheet (using overload that returns the index)
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sheet2";
                Cells cells2 = sheet2.Cells;

                // Create the same shared formula on the second sheet
                cells2["B1"].SetSharedFormula("=A1", 101, 1);
                Console.WriteLine("Shared formula created on Sheet2 spanning 101 rows.");

                // Verify the formula in the last cell of the shared block on the second sheet
                Console.WriteLine("Formula in B101 (Sheet2): " + cells2["B101"].Formula);

                // Save the workbook to a file
                string outputPath = "SharedFormulaDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
