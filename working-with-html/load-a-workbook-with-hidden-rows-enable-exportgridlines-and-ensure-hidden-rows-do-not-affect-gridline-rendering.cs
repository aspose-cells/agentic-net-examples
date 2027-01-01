using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsGridLinesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file (ensure the file exists at this location)
            string sourceFile = "input.xlsx";

            // Path for the generated HTML output
            string htmlOutput = "output.html";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(sourceFile))
            {
                Console.Error.WriteLine($"Input file not found: {Path.GetFullPath(sourceFile)}");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(sourceFile);

                // ------------------------------------------------------------
                // 2. Access the first worksheet and configure it
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];

                // Make sure gridlines are visible in the worksheet
                sheet.IsGridlinesVisible = true;

                // Hide a few rows to simulate hidden rows in the source file
                // Row indices are zero‑based. Here we hide rows 3, 4 and 5 (i.e., Excel rows 4‑6)
                sheet.Cells.Rows[3].IsHidden = true;
                sheet.Cells.Rows[4].IsHidden = true;
                sheet.Cells.Rows[5].IsHidden = true;

                // ------------------------------------------------------------
                // 3. Prepare HTML save options with ExportGridLines enabled
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export the visual grid lines that appear in Excel
                    ExportGridLines = true
                    // By default hidden rows/columns are not exported, which satisfies the requirement
                };

                // ------------------------------------------------------------
                // 4. Save the workbook as HTML using the configured options
                // ------------------------------------------------------------
                workbook.Save(htmlOutput, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to HTML with gridlines at: {Path.GetFullPath(htmlOutput)}");
                Console.WriteLine("Hidden rows were excluded from the rendering, so gridlines appear continuous.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}