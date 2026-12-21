// Title: Auto‑fit Excel column widths to fit varied cell text (bold, italic, Unicode) using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells auto fit column width for cells containing mixed language characters | How to prevent text clipping when generating Excel files with Aspose.Cells | Resize Excel columns based on bold and italic cell styles using Aspose.Cells C# | Programmatically adjust column width to accommodate long strings in Aspose.Cells | Measure pixel width of cell content for column sizing with Aspose.Cells in C#
// Tags: Aspose.Cells AutoFitColumn for Unicode text | C# dynamic Excel column width adjustment | auto‑sizing Excel columns based on cell style | preventing text clipping in generated spreadsheets | column width calculation using Aspose.Cells API

using System;
using Aspose.Cells;

// The example creates a workbook, fills cells with text of different lengths, fonts, and languages, then iterates over each used column and calls AutoFitColumn to automatically resize column widths so that all content—including bold, italic, and Unicode characters—fits without clipping, and finally saves the file as AdjustedColumns.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook with varied content
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate cells with data of different lengths and fonts
            sheet.Cells["A1"].PutValue("Short");
            sheet.Cells["A2"].PutValue("A much longer piece of text that should widen the column");
            sheet.Cells["A3"].PutValue("Medium length");
            sheet.Cells["B1"].PutValue("12345");
            sheet.Cells["B2"].PutValue("67890");
            sheet.Cells["C1"].PutValue("Normal");
            sheet.Cells["C2"].PutValue("Bold Text");
            sheet.Cells["C2"].GetStyle().Font.IsBold = true;
            sheet.Cells["C3"].PutValue("Italic Text");
            sheet.Cells["C3"].GetStyle().Font.IsItalic = true;
            sheet.Cells["D1"].PutValue("VeryVeryVeryLongWordWithoutSpaces");
            sheet.Cells["E1"].PutValue("Mixed 文字 and English");

            // -----------------------------------------------------------------
            // 2. Auto‑fit each column to its content
            // -----------------------------------------------------------------
            int maxCol = sheet.Cells.MaxDataColumn;
            for (int col = 0; col <= maxCol; col++)
            {
                try
                {
                    // Adjust column width based on the cells in this column
                    sheet.AutoFitColumn(col);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error auto‑fitting column {col}: {ex.Message}");
                }
            }

            // -----------------------------------------------------------------
            // 3. Save the adjusted workbook
            // -----------------------------------------------------------------
            workbook.Save("AdjustedColumns.xlsx", SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved as 'AdjustedColumns.xlsx' with column widths adjusted to fit content.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}
