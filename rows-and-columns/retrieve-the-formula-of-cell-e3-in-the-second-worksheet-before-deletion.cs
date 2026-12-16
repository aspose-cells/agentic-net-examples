// Title: How to read the formula in cell E3 of the second worksheet before deleting it with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get formula from a specific cell before removing the worksheet | retrieve cell E3 formula in second sheet using Aspose.Cells .NET | read Excel cell formula with Aspose.Cells then delete the worksheet | C# Aspose.Cells example to fetch formula prior to worksheet removal | how to access a formula in a worksheet before deletion with Aspose.Cells
// Tags: Aspose.Cells read cell formula C# | retrieve Excel formula before worksheet removal | C# delete worksheet after extracting formula | access cell E3 formula Aspose.Cells | Aspose.Cells workbook sheet deletion workflow

using System;
using Aspose.Cells;

namespace RetrieveFormulaBeforeDeletion
{
    // The example creates a workbook, adds a second worksheet named "SecondSheet", populates cells A1‑A5, assigns the formula "=SUM(A1:A5)" to cell E3, reads and prints that formula, then removes the second worksheet and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with two worksheets.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Ensure there are at least two worksheets.
                // The default workbook contains one worksheet; add a second one.
                int secondSheetIndex = workbook.Worksheets.Add();
                Worksheet secondSheet = workbook.Worksheets[secondSheetIndex];
                secondSheet.Name = "SecondSheet";

                // Populate some data in the second worksheet (optional).
                secondSheet.Cells["A1"].PutValue(10);
                secondSheet.Cells["A2"].PutValue(20);
                secondSheet.Cells["A3"].PutValue(30);
                secondSheet.Cells["A4"].PutValue(40);
                secondSheet.Cells["A5"].PutValue(50);

                // Set a formula in cell E3 of the second worksheet.
                // Example formula: sum of A1:A5.
                secondSheet.Cells["E3"].Formula = "=SUM(A1:A5)";

                // -----------------------------------------------------------------
                // 2. Retrieve the formula from cell E3 BEFORE deleting the worksheet.
                // -----------------------------------------------------------------
                string formulaBeforeDeletion = secondSheet.Cells["E3"].Formula;

                Console.WriteLine("Formula in cell E3 of the second worksheet (before deletion):");
                Console.WriteLine(formulaBeforeDeletion);

                // -----------------------------------------------------------------
                // 3. Delete the second worksheet.
                // -----------------------------------------------------------------
                workbook.Worksheets.RemoveAt(secondSheetIndex);

                // -----------------------------------------------------------------
                // 4. (Optional) Save the workbook to verify that the first worksheet remains.
                // -----------------------------------------------------------------
                string outputPath = "ResultWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" after deleting the second worksheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
