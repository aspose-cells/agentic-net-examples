// Title: Merge a header row across columns and set a navy blue fill with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells merge cells A1 to E1 and set background color | apply navy blue fill to merged header range using Aspose.Cells .NET | how to create and style a merged header row in an Excel workbook with Aspose.Cells | Aspose.Cells C# set solid background and centered text for merged cells | save merged header cells as Xlsx with Aspose.Cells in C#
// Tags: merge header row Aspose.Cells C# | navy fill style Aspose.Cells | solid background style Aspose.Cells | apply style flag all Aspose.Cells | save workbook as Xlsx Aspose.Cells | centered text merged cells Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace MergeHeaderExample
{
    // The example creates a new workbook, merges cells A1 through E1 on the first worksheet, defines a solid navy background style with white bold centered text, applies the style to the merged range, and saves the file as MergedHeader.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some header text (optional, just for demonstration).
                worksheet.Cells["A1"].PutValue("Report Title");
                worksheet.Cells["B1"].PutValue(string.Empty);
                worksheet.Cells["C1"].PutValue(string.Empty);
                worksheet.Cells["D1"].PutValue(string.Empty);
                worksheet.Cells["E1"].PutValue(string.Empty);

                // Define the range that spans the header row (A1 to E1).
                // Use fully qualified Aspose.Cells.Range to avoid ambiguity with System.Range.
                Aspose.Cells.Range headerRange = worksheet.Cells.CreateRange("A1", "E1");

                // Merge the cells in the defined range.
                headerRange.Merge();

                // Create a style with navy blue fill.
                Style navyStyle = workbook.CreateStyle();
                navyStyle.Pattern = BackgroundType.Solid;               // Use solid fill.
                navyStyle.ForegroundColor = Color.Navy;                 // Set fill color.
                navyStyle.Font.Color = Color.White;                     // Make text readable.
                navyStyle.Font.IsBold = true;                           // Emphasize header.
                navyStyle.HorizontalAlignment = TextAlignmentType.Center;
                navyStyle.VerticalAlignment = TextAlignmentType.Center;

                // Define which style attributes to apply.
                StyleFlag flag = new StyleFlag { All = true };

                // Apply the style to the merged header range.
                headerRange.ApplyStyle(navyStyle, flag);

                // Save the workbook to a file.
                string outputPath = "MergedHeader.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
