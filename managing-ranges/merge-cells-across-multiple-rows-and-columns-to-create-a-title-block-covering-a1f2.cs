// Title: How to merge cells A1:F2 into a centered title block and apply styling with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge range A1:F2 and add bold centered title | Create a title block spanning multiple rows in Excel using Aspose.Cells .NET | Apply font size, bold and center alignment to a merged cell range with Aspose.Cells | Set row heights for a merged title area in an Aspose.Cells workbook | Save a workbook containing a merged title block as XLSX with Aspose.Cells C#
// Tags: Cells.Merge method example | merged range styling Aspose.Cells | row height adjustment Aspose.Cells | XLSX workbook saving Aspose.Cells | title block creation Aspose.Cells

using System;
using Aspose.Cells;

// The C# program creates a new XLSX workbook, merges cells A1:F2 on the first worksheet to form a title block, inserts the text "Sales Report 2024", applies a bold 16‑point centered style, adjusts the heights of the first two rows for better appearance, and saves the file as TitleBlock.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Merge cells from A1 to F2 (rows 0-1, columns 0-5)
            // Parameters: firstRow, firstColumn, totalRows, totalColumns
            worksheet.Cells.Merge(0, 0, 2, 6);

            // Set the title text in the merged cell (A1)
            Cell titleCell = worksheet.Cells["A1"];
            titleCell.PutValue("Sales Report 2024");

            // Create a style for the title
            Style titleStyle = workbook.CreateStyle();
            titleStyle.Font.IsBold = true;
            titleStyle.Font.Size = 16;
            titleStyle.HorizontalAlignment = TextAlignmentType.Center;
            titleStyle.VerticalAlignment = TextAlignmentType.Center;

            // Apply the style to the merged range (A1)
            titleCell.SetStyle(titleStyle);

            // Optionally adjust row heights for better appearance
            worksheet.Cells.SetRowHeight(0, 30); // Row 1
            worksheet.Cells.SetRowHeight(1, 30); // Row 2

            // Save the workbook to a file
            string outputPath = "TitleBlock.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
