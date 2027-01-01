using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ExportHiddenWorksheetDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output HTML file
            string outputHtmlPath = Path.Combine(Environment.CurrentDirectory, "ExportDemo.html");

            // Create a new workbook
            Workbook workbook = new Workbook();

            // -------------------------------------------------
            // 1. Prepare the visible worksheet with data that
            //    would normally overflow the cell width.
            // -------------------------------------------------
            Worksheet visibleSheet = workbook.Worksheets[0];
            visibleSheet.Name = "VisibleData";

            // Put a long text into a cell to cause overflow
            string longText = new string('A', 200);
            visibleSheet.Cells["A1"].PutValue(longText);

            // Use the recommended way to create a style (avoid obsolete constructor)
            Style style = workbook.CreateStyle();
            style.HorizontalAlignment = TextAlignmentType.Left;
            visibleSheet.Cells["A1"].SetStyle(style);

            // Add a simple chart to demonstrate HtmlCrossType.FitToCell (if supported)
            int chartIndex = visibleSheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = visibleSheet.Charts[chartIndex];
            chart.NSeries.Add("A1:A1", false);
            chart.Title.Text = "Demo Chart";

            // -------------------------------------------------
            // 2. Add a hidden worksheet that also contains data.
            // -------------------------------------------------
            int hiddenSheetIndex = workbook.Worksheets.Add();
            Worksheet hiddenSheet = workbook.Worksheets[hiddenSheetIndex];
            hiddenSheet.Name = "HiddenSheet";
            hiddenSheet.IsVisible = false; // Mark as hidden
            hiddenSheet.Cells["B2"].PutValue("This sheet should NOT appear in HTML.");

            // -------------------------------------------------
            // 3. Configure HtmlSaveOptions:
            //    - Do NOT export hidden worksheets.
            //    - Use HtmlCrossType.FitToCell to limit overflow (if the property exists in the used version).
            // -------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportHiddenWorksheet = false
            };

            // Attempt to set HtmlCrossType if the property is available in the current Aspose.Cells version
            try
            {
                // The HtmlCrossType property may not exist in older versions; use reflection to set it safely.
                var prop = typeof(HtmlSaveOptions).GetProperty("HtmlCrossType");
                if (prop != null && prop.CanWrite)
                {
                    prop.SetValue(htmlOptions, HtmlCrossType.FitToCell);
                }
            }
            catch
            {
                // Ignore if the property cannot be set; the export will proceed with default behavior.
            }

            // -------------------------------------------------
            // 4. Save the workbook to HTML using the configured options.
            // -------------------------------------------------
            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"HTML file successfully saved to: {outputHtmlPath}");
                Console.WriteLine("Verification steps:");
                Console.WriteLine("- The hidden worksheet should NOT be present in the HTML.");
                Console.WriteLine("- The long text in A1 should be clipped to the cell width (FitToCell) if supported.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the HTML file:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}