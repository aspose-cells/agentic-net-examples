// Title: Set column width to 20 characters for columns D through F with Range.EntireColumn in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set width of columns D to F to 20 characters | Using Range.EntireColumn to change column widths in a .NET workbook | Programmatically adjust multiple column widths with Aspose.Cells API | How to apply the same column width to a range of columns in Aspose.Cells | C# example for looping worksheet.Cells.SetColumnWidth over selected columns
// Tags: Range.EntireColumn column width setting | Aspose.Cells SetColumnWidth multiple columns | CreateRange for specific columns D-F Aspose.Cells | Workbook column formatting Aspose.Cells .NET | C# adjust column width D-F Aspose.Cells

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// Shows how to create a range covering columns D‑F, retrieve its EntireColumn range, and loop through each column to set the width to 20 characters using worksheet.Cells.SetColumnWidth, then save the workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Create a range that covers columns D through F in the first row (row index 0)
            // Column indices are zero‑based: D = 3, E = 4, F = 5
            AsposeRange range = worksheet.Cells.CreateRange(0, 3, 1, 3); // 1 row, 3 columns

            // Get the entire column range for the selected columns
            AsposeRange entireColumnRange = range.EntireColumn;

            // Calculate the last column index
            int lastColumn = entireColumnRange.FirstColumn + entireColumnRange.ColumnCount - 1;

            // Set each column's width to 20 characters
            for (int col = entireColumnRange.FirstColumn; col <= lastColumn; col++)
            {
                // Width is specified in characters
                worksheet.Cells.SetColumnWidth(col, 20);
            }

            // Save the workbook
            string outputPath = "ColumnsWidthDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
