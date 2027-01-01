// Title: Save an Excel workbook with DataBar conditional formatting as HTML while preserving DataBar visuals using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export workbook to HTML with DataBar conditional formatting preserved | How to render Excel DataBar as image in HTML using Aspose.Cells .NET | Aspose.Cells HtmlSaveOptions DataBarRenderMode Image example | Convert Excel file with DataBar conditional formatting to HTML in C# | Preserve conditional formatting DataBar when saving Excel as HTML with Aspose.Cells
// Tags: Aspose.Cells HTML export DataBarRenderMode | C# export Excel DataBar conditional formatting to HTML | DataBar conditional formatting image rendering Aspose.Cells | HtmlSaveOptions preserve conditional formats .NET | Excel to HTML conversion with DataBar visuals

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsDataBarHtmlExport
{
    // The example loads an Excel workbook (creating a sample with a LightGreen DataBar if needed), configures HtmlSaveOptions to render DataBars as images, and saves the workbook as an HTML file that retains the DataBar visualizations across all worksheets.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "DataBarConditionalFormatting.xlsx";
            string outputPath = "DataBarExport.html";

            try
            {
                // Ensure the input workbook exists; if not, create a sample workbook with a DataBar conditional format
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbookWithDataBar(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook (file existence already verified)
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

                // Configure HTML save options to export DataBar visualizations
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export all worksheets
                    ExportActiveWorksheetOnly = false,

                    // Render DataBars as images in the HTML output
                    DataBarRenderMode = DataBarRenderMode.Image
                };

                // Save the workbook as HTML with the configured options
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook saved as HTML with DataBar visuals at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="filePath">The full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithDataBar(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate sample data
                cells["A1"].PutValue("Score");
                cells["A2"].PutValue(10);
                cells["A3"].PutValue(30);
                cells["A4"].PutValue(70);
                cells["A5"].PutValue(90);

                // Add a conditional formatting collection
                int cfIndex = ws.ConditionalFormattings.Add();
                var cf = ws.ConditionalFormattings[cfIndex];

                // Define the range A2:A5 (zero‑based indices)
                CellArea area = new CellArea
                {
                    StartRow = 1,   // Row 2
                    StartColumn = 0, // Column A
                    EndRow = 4,     // Row 5
                    EndColumn = 0   // Column A
                };
                cf.AddArea(area);

                // Add a DataBar condition
                int conditionIndex = cf.AddCondition(FormatConditionType.DataBar);
                var condition = cf[conditionIndex];

                // Configure the DataBar appearance
                condition.DataBar.MinLength = 0;    // Minimum length percentage
                condition.DataBar.MaxLength = 100; // Maximum length percentage
                condition.DataBar.Color = Color.LightGreen; // Bar color

                // Save the workbook
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
