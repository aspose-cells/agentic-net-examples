// Title: Merge a header row, apply bold font, and center text in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge cells A1:D1 and set bold centered header | Create a merged header row with bold text in an Excel workbook using Aspose.Cells .NET | Set horizontal alignment to center for merged cells in Aspose.Cells C# example | AutoFit the first row after merging header cells with Aspose.Cells for .NET | Save a workbook with a merged header as .xlsx using Aspose.Cells C#
// Tags: merge cells header Aspose.Cells C# | apply bold style merged range Aspose.Cells | center text horizontal alignment Aspose.Cells | autofit row after merging Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace MergeHeaderExample
{
    // The example creates a new workbook, merges cells A1 through D1 on the first worksheet to form a header, inserts "Sales Report Q1", applies a bold font style with centered horizontal alignment, auto‑fits the first row height, and saves the file as MergedHeader.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the range that will become the header (e.g., A1 to D1)
                Aspose.Cells.Range headerRange = worksheet.Cells.CreateRange("A1", "D1");

                // Merge the cells in the header range
                headerRange.Merge();

                // Put the header text into the merged cell (top‑left cell of the range)
                worksheet.Cells["A1"].PutValue("Sales Report Q1");

                // Create a style with bold font and centered horizontal alignment
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.HorizontalAlignment = TextAlignmentType.Center;

                // Apply the style to the merged cell (the style propagates to the whole merged area)
                worksheet.Cells["A1"].SetStyle(headerStyle);

                // Optionally, adjust the row height to better display the header
                worksheet.AutoFitRow(0);

                // Save the workbook to a file
                string outputPath = "MergedHeader.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
