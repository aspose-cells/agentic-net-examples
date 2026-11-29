// Title: Move a worksheet to a specific index within the same workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells move worksheet to index 1 in same workbook | reorder Excel sheets programmatically with Aspose.Cells .NET | using Worksheet.MoveTo to change sheet order in Aspose.Cells | Aspose.Cells example for moving a worksheet to a new position | how to change worksheet order in an Excel file using C# Aspose.Cells
// Tags: Aspose.Cells Worksheet.MoveTo method | reorder worksheets Aspose.Cells .NET | move Excel sheet to specific index C# | change worksheet order programmatically Aspose.Cells | Excel workbook sheet positioning Aspose.Cells

using System;
using Aspose.Cells;

// The sample creates a workbook with three sheets, displays the original order, moves the sheet named "ThirdSheet" to index 1 using Worksheet.MoveTo, shows the updated order, and saves the file as MovedWorksheetDemo.xlsx.
class Program
{
    static void Main()
    {
        // Path where the resulting workbook will be saved
        const string outputPath = "MovedWorksheetDemo.xlsx";

        try
        {
            // Create a new workbook (contains a default sheet named "Sheet1")
            Workbook workbook = new Workbook();

            // Add additional worksheets for demonstration
            Worksheet sheet2 = workbook.Worksheets.Add("SecondSheet");
            Worksheet sheet3 = workbook.Worksheets.Add("ThirdSheet");

            // Populate each sheet with a simple identifier so we can see the order later
            workbook.Worksheets[0].Cells["A1"].PutValue("This is Sheet1");
            sheet2.Cells["A1"].PutValue("This is SecondSheet");
            sheet3.Cells["A1"].PutValue("This is ThirdSheet");

            // Display the original order of worksheets
            Console.WriteLine("Original worksheet order:");
            PrintWorksheetOrder(workbook);

            // Move "ThirdSheet" to index 1 (second position, zero‑based)
            // After the move the order should be: Sheet1, ThirdSheet, SecondSheet
            Worksheet sheetToMove = workbook.Worksheets["ThirdSheet"];
            sheetToMove.MoveTo(1);

            // Display the new order after moving
            Console.WriteLine("\nWorksheet order after moving \"ThirdSheet\" to index 1:");
            PrintWorksheetOrder(workbook);

            // Save the workbook to disk
            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <param name="workbook">The workbook whose worksheets will be listed.</param>
    private static void PrintWorksheetOrder(Workbook workbook)
    {
        for (int i = 0; i < workbook.Worksheets.Count; i++)
        {
            Worksheet ws = workbook.Worksheets[i];
            Console.WriteLine($"  Index {i}: {ws.Name}");
        }
    }
}
