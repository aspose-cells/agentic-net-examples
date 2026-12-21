// Title: Create an XLSX workbook, merge cells L5:M7, and apply an italic gray style with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge cells L5:M7 and set italic font with gray background | How to apply a custom style to a merged range in an XLSX file using Aspose.Cells for .NET | C# example for merging cells and adding solid gray fill with Aspose.Cells | Save a workbook after merging cells and styling them with Aspose.Cells | Create a merged cell range with italic text using Aspose.Cells in C#
// Tags: merge cells range Aspose.Cells C# | custom style for merged range Aspose.Cells | italic font gray fill Aspose.Cells | save workbook as XLSX Aspose.Cells | create style with solid background Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsMergeAndStyleDemo
{
    // The sample creates a new workbook, merges the L5:M7 range on the first worksheet, defines a custom style with italic font and a gray solid fill, applies the style to the merged cells, inserts sample text, and saves the file as an XLSX workbook using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the start row/column for the merge (zero‑based indexes)
                // L5 corresponds to row 4, column 11
                int startRow = 4;      // Row 5
                int startColumn = 11;  // Column L
                int totalRows = 3;     // Rows 5,6,7
                int totalColumns = 2;  // Columns L and M

                // Merge the range L5:M7
                worksheet.Cells.Merge(startRow, startColumn, totalRows, totalColumns);

                // Create a custom style: italic font and gray solid fill
                Style customStyle = workbook.CreateStyle();
                customStyle.Font.IsItalic = true;
                customStyle.ForegroundColor = Color.Gray;
                customStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the merged range
                // Use fully qualified Aspose.Cells.Range to avoid conflict with System.Range
                Aspose.Cells.Range mergedRange = worksheet.Cells.CreateRange("L5:M7");
                mergedRange.ApplyStyle(customStyle, new StyleFlag
                {
                    Font = true,
                    CellShading = true
                });

                // Optionally put some text into the merged cell to see the style
                worksheet.Cells["L5"].PutValue("Merged & Styled");

                // Save the workbook to an XLSX file
                string outputPath = "MergedStyledWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook successfully created and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
