// Title: Export an Excel workbook to HTML with best‑fit layout while preserving conditional formatting using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export workbook to HTML with PresentationPreference true | how to keep conditional formatting when saving Excel as HTML using Aspose.Cells | C# example converting Excel to best‑fit HTML that retains conditional formatting | save Excel file as HTML with grid lines and conditional styles in Aspose.Cells .NET | generate HTML from an Excel workbook preserving cell styles and conditional rules in C#
// Tags: Aspose.Cells HtmlSaveOptions PresentationPreference | export conditional formatting to HTML Aspose.Cells | C# Excel to HTML best-fit layout | preserve cell styles during HTML conversion Aspose | conditional formatting rule export Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample creates a workbook, fills cells A1‑A10 with numeric values, adds a conditional formatting rule that highlights values greater than 50 with a light coral background, configures HtmlSaveOptions to use PresentationPreference for a best‑fit HTML layout, and saves the workbook as an HTML file while retaining the conditional formatting and cell styles.
    class Program
    {
        static void Main(string[] args)
        {
            // Output HTML file path
            string outputHtmlPath = "WorkbookWithConditionalFormatting.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill numeric data in column A (A1..A10 = 0,10,20,...,90)
                for (int i = 0; i < 10; i++)
                {
                    cells[i, 0].PutValue(i * 10);
                }

                // ------------------------------------------------------------
                // 2. Add a conditional formatting rule:
                //    Highlight cells in column A that are greater than 50
                //    with a light red background.
                // ------------------------------------------------------------
                ConditionalFormattingCollection cfCollection = sheet.ConditionalFormattings;
                int cfIndex = cfCollection.Add();                         // Add a new CF range
                FormatConditionCollection fcCollection = cfCollection[cfIndex];

                // Define the range A1:A10
                CellArea area = new CellArea
                {
                    StartRow = 0,
                    StartColumn = 0,
                    EndRow = 9,
                    EndColumn = 0
                };
                fcCollection.AddArea(area);

                // Condition: Cell value > 50
                int conditionIndex = fcCollection.AddCondition(
                    FormatConditionType.CellValue,
                    OperatorType.GreaterThan,
                    "50",
                    null); // formula2 not required for CellValue type
                FormatCondition condition = fcCollection[conditionIndex];

                // Style to apply when condition is true
                Style style = workbook.CreateStyle();
                style.ForegroundColor = Color.LightCoral;
                style.Pattern = BackgroundType.Solid;
                condition.Style = style;

                // ------------------------------------------------------------
                // 3. Configure HTML save options.
                //    - PresentationPreference = true  (best‑fit layout)
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    PresentationPreference = true
                    // ExportGridLines = true; // optional
                };

                // ------------------------------------------------------------
                // 4. Save the workbook as an HTML file using the configured options.
                // ------------------------------------------------------------
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved as HTML to \"{outputHtmlPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the conversion process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
