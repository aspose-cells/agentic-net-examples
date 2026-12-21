// Title: Add an HTML tooltip with full cell text while preserving overflow using Aspose.Cells in C#
// Common Searches: how to show full cell value in a tooltip using Aspose.Cells HtmlString C# | preserve cell overflow and display tooltip with long text in Aspose.Cells HTML export | Aspose.Cells C# add title attribute to a cell for tooltip without affecting overflow | use HtmlCrossType.Default with AddTooltipText to keep overflow behavior in Excel files | display long text in Excel cell tooltip using Aspose.Cells example C#
// Tags: Aspose.Cells HtmlString tooltip | C# add title attribute cell | preserve cell overflow Aspose.Cells | display long text tooltip Excel | HtmlCrossType.Default AddTooltipText C#

using System;
using Aspose.Cells;

// The sample creates a workbook, writes a long string to cell A1, and assigns an HtmlString that wraps the text in a <div> with a title attribute. The title attribute provides a tooltip showing the full content while the cell continues to overflow visually. Column width is adjusted, and the workbook is saved as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // 2. Put a long text into cell A1 to demonstrate overflow.
            string longText = "This is a very long piece of text that will normally overflow the cell boundaries when displayed in the grid. " +
                              "We want the full content to be visible via a tooltip while keeping the original overflow behavior.";
            Cell cell = worksheet.Cells["A1"];
            cell.PutValue(longText);

            // 3. Since Aspose.Cells.GridDesktop is not referenced, use standard Cell.HtmlString.
            //    Embed the full text in a <div> with a title attribute so that Excel shows it as a tooltip.
            cell.HtmlString = $"<div title=\"{System.Security.SecurityElement.Escape(longText)}\">" +
                              $"{System.Security.SecurityElement.Escape(longText)}</div>";
            Console.WriteLine("Used Cell.HtmlString with HTML tooltip to simulate full content display.");

            // 4. Adjust column width to make overflow visible.
            worksheet.Cells.SetColumnWidth(0, 20); // Column A width

            // 5. Save the workbook to an XLSX file.
            string outputPath = "HtmlCrossTypeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'. Open it with Excel to see the tooltip behavior.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
