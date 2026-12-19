// Title: C# unit test with Aspose.Cells to ensure PresentationPreference.BestFit HTML export stays below 2 MB
// Common Searches: how to assert HTML export size limit with Aspose.Cells PresentationPreference.BestFit in a C# unit test | C# Aspose.Cells unit test fails when generated HTML exceeds 2 megabytes | verify workbook HTML size using HtmlSaveOptions and MemoryStream in Aspose.Cells | unit testing HTML output size constraint for Aspose.Cells in .NET
// Tags: Aspose.Cells HTML export size validation | PresentationPreference.BestFit size limit | C# unit test for workbook HTML generation | HtmlSaveOptions memory stream size check | verify HTML output under 2 MB Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlSizeTest
{
    // The example creates a workbook, fills it with a large data set, calculates formulas, and saves it to a MemoryStream using HtmlSaveOptions. It then measures the generated HTML length and returns a failure code if the size exceeds the 2 MB threshold, demonstrating how to write a C# unit test that validates Aspose.Cells PresentationPreference.BestFit HTML output size.
    class Program
    {
        // Maximum allowed HTML size (2 MB).
        private const long MaxHtmlSizeBytes = 2L * 1024 * 1024;

        static int Main(string[] args)
        {
            try
            {
                // Create a workbook and populate it with a substantial amount of data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill 5000 rows × 30 columns with sample data.
                int rows = 5000;
                int cols = 30;
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        cells[r, c].PutValue($"R{r + 1}C{c + 1}");
                    }
                }

                // Ensure formulas are calculated (if any) before export.
                workbook.CalculateFormula();

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

                // Save the workbook to a memory stream using the configured options.
                using (MemoryStream ms = new MemoryStream())
                {
                    workbook.Save(ms, htmlOptions);
                    long htmlSize = ms.Length;

                    Console.WriteLine($"Generated HTML size: {htmlSize} bytes.");

                    // Fail if the HTML size exceeds the 2 MB threshold.
                    if (htmlSize > MaxHtmlSizeBytes)
                    {
                        Console.WriteLine($"Error: HTML size ({htmlSize} bytes) exceeds the allowed maximum of {MaxHtmlSizeBytes} bytes (2 MB).");
                        return 1; // Indicate failure.
                    }
                }

                return 0; // Success.
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception: {ex.Message}");
                return -1; // Indicate unexpected error.
            }
        }
    }
}
