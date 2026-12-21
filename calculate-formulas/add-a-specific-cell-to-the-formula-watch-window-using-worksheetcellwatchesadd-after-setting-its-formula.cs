// Title: Add a cell to the Formula Watch Window after assigning a formula with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add cell to formula watch window after setting formula | How to use Worksheet.CellWatches.Add to monitor a formula result in .NET | Retrieve details of a cell watch after workbook.CalculateFormula in Aspose.Cells | Save a workbook that includes a formula watch list using Aspose.Cells for .NET | Example of adding C3 to the formula watch list with Aspose.Cells C#
// Tags: Worksheet.CellWatches.Add method | formula watch list Aspose.Cells | cell watch details retrieval | workbook.CalculateFormula usage | saving workbook with formula watch

using System;
using Aspose.Cells;

// The example creates a new workbook, fills cells A1‑B2 with values, assigns a SUM formula to C3, calculates the workbook, adds C3 to the Formula Watch Window via Worksheet.CellWatches.Add, retrieves the watch's index, name, row, column, and evaluated value, and saves the workbook as WatchDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "WatchDemo";

            // Populate some sample data
            worksheet.Cells["A1"].PutValue(5);
            worksheet.Cells["A2"].PutValue(10);
            worksheet.Cells["B1"].PutValue(3);
            worksheet.Cells["B2"].PutValue(7);

            // Set a formula in cell C3
            Cell formulaCell = worksheet.Cells["C3"];
            formulaCell.Formula = "=SUM(A1:B2)";

            // Calculate the workbook so the formula result is available
            workbook.CalculateFormula();

            // Add the cell to the Formula Watch Window
            // The Add method expects the cell name (e.g., "C3")
            int watchIndex = worksheet.CellWatches.Add("C3");

            // Retrieve the added watch to display its details
            CellWatch addedWatch = worksheet.CellWatches[watchIndex];
            object watchValue = worksheet.Cells[addedWatch.CellName].Value; // Get the evaluated value

            Console.WriteLine("Cell Watch Added:");
            Console.WriteLine($"  Index      : {watchIndex}");
            Console.WriteLine($"  Cell Name  : {addedWatch.CellName}");
            Console.WriteLine($"  Row        : {addedWatch.Row}");
            Console.WriteLine($"  Column     : {addedWatch.Column}");
            Console.WriteLine($"  Value      : {watchValue}");

            // Save the workbook to verify the watch is persisted (if opened in Aspose.Cells UI)
            string outputPath = "WatchDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
