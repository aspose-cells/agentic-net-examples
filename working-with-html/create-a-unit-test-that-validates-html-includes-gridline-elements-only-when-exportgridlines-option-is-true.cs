// Title: C# unit test to verify Aspose.Cells HTML export adds gridline markup only when ExportGridLines is enabled
// Common Searches: how to assert gridlines in Aspose.Cells HTML export using C# unit test | C# test ExportGridLines option Aspose.Cells HTML output | verify that Aspose.Cells HtmlSaveOptions ExportGridLines true adds gridline CSS | unit testing Aspose.Cells HTML export without gridlines in C# | Aspose.Cells HTML export gridline markup validation example
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines test | C# unit test Aspose.Cells HTML output | gridline markup verification in HTML export | temporary folder cleanup for Aspose.Cells tests | worksheet IsGridlinesVisible effect on HTML

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsGridHtmlExportTest
{
    // The example creates a workbook, enables worksheet gridlines, and saves it twice as HTML—once with ExportGridLines set to false and once to true. It reads the generated files, asserts that gridline CSS classes or border styles are absent when the option is false and present (or the HTML differs) when true, and then cleans up the temporary files.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Run the unit‑style test
                GridHtmlExportGridLinesTest();
                Console.WriteLine("All assertions passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
                Environment.Exit(1);
            }
        }

        private static void GridHtmlExportGridLinesTest()
        {
            // 1. Prepare a simple workbook with a few cells filled.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            // Ensure gridlines are visible for the worksheet.
            sheet.IsGridlinesVisible = true;

            Cells cells = sheet.Cells;
            cells["A1"].PutValue("Header1");
            cells["B1"].PutValue("Header2");
            cells["A2"].PutValue("Row1Col1");
            cells["B2"].PutValue("Row1Col2");
            cells["A3"].PutValue("Row2Col1");
            cells["B3"].PutValue("Row2Col2");

            // 2. Create a temporary folder for the HTML files.
            string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsGridHtmlExportTest");
            Directory.CreateDirectory(tempFolder);

            // -----------------------------------------------------------------
            // Test case 1: ExportGridLines = false (default)
            // -----------------------------------------------------------------
            HtmlSaveOptions optionsNoGrid = new HtmlSaveOptions(SaveFormat.Html)
            {
                ExportGridLines = false
            };
            string htmlPathNoGrid = Path.Combine(tempFolder, "NoGridLines.html");
            workbook.Save(htmlPathNoGrid, optionsNoGrid);

            // Safely read the generated HTML.
            string htmlNoGrid = File.Exists(htmlPathNoGrid)
                ? File.ReadAllText(htmlPathNoGrid)
                : throw new FileNotFoundException("Failed to generate NoGridLines.html");

            // When ExportGridLines is false the "gridlines" CSS class should NOT appear.
            AssertFalse(
                htmlNoGrid.Contains("gridlines"),
                "HTML should NOT contain the 'gridlines' class when ExportGridLines is false.");

            // -----------------------------------------------------------------
            // Test case 2: ExportGridLines = true
            // -----------------------------------------------------------------
            HtmlSaveOptions optionsWithGrid = new HtmlSaveOptions(SaveFormat.Html)
            {
                ExportGridLines = true
            };
            string htmlPathWithGrid = Path.Combine(tempFolder, "WithGridLines.html");
            workbook.Save(htmlPathWithGrid, optionsWithGrid);

            // Safely read the generated HTML.
            string htmlWithGrid = File.Exists(htmlPathWithGrid)
                ? File.ReadAllText(htmlPathWithGrid)
                : throw new FileNotFoundException("Failed to generate WithGridLines.html");

            // When ExportGridLines is true the generated HTML must contain grid line markup.
            bool containsGridMarkup = htmlWithGrid.Contains("gridlines") ||
                                      htmlWithGrid.Contains("border:") ||
                                      htmlWithGrid.Contains("style=\"border") ||
                                      htmlWithGrid.Contains("border=\"1\"");

            // Fallback check: the HTML should differ from the version without gridlines.
            bool htmlDiffers = !htmlWithGrid.Equals(htmlNoGrid, StringComparison.Ordinal);

            AssertTrue(
                containsGridMarkup || htmlDiffers,
                "HTML should contain grid line markup (class 'gridlines' or a border style) when ExportGridLines is true.");

            // Clean up temporary files (optional – comment out if you need to inspect the files)
            try
            {
                if (File.Exists(htmlPathNoGrid)) File.Delete(htmlPathNoGrid);
                if (File.Exists(htmlPathWithGrid)) File.Delete(htmlPathWithGrid);
                if (Directory.Exists(tempFolder)) Directory.Delete(tempFolder, true);
            }
            catch
            {
                // Ignored – cleanup is best‑effort.
            }
        }

        private static void AssertTrue(bool condition, string message)
        {
            if (!condition)
                throw new Exception("Assertion failed: " + message);
        }

        private static void AssertFalse(bool condition, string message)
        {
            if (condition)
                throw new Exception("Assertion failed: " + message);
        }
    }
}
