// Title: Generate compact HTML from an Excel workbook with auto‑fit columns using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to HTML with auto‑fit column widths | How to create compact HTML output from .xlsx using HtmlSaveOptions in .NET | Set PresentationPreference to auto‑fit when saving workbook as HTML with Aspose.Cells | C# example converting Excel file to HTML with minimized column width | Aspose.Cells HTML conversion preserving column layout automatically
// Tags: Aspose.Cells HtmlSaveOptions auto‑fit columns | C# Excel to HTML conversion | PresentationPreference.AutoFit HTML export | compact column layout Aspose.Cells | auto‑fit column widths .NET

using System;
using System.IO;
using Aspose.Cells;
using System.Drawing; // Required for Color

namespace ExcelToHtmlWithAutoFit
{
    // The sample loads an Excel workbook (or creates one if missing), configures HtmlSaveOptions with PresentationPreference enabled to auto‑fit column widths for a compact HTML layout, and saves the workbook as an HTML file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output paths
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            // Ensure the input file exists; if not, create a simple workbook for demonstration
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            try
            {
                // Load the workbook (file existence already verified)
                Workbook workbook = new Workbook(inputPath);

                // Configure HTML save options to auto‑fit columns for a compact layout
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                htmlOptions.PresentationPreference = true; // AutoFit enabled

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully converted to HTML at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate some sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(120);
                cells["C2"].PutValue(0.5);

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(85);
                cells["C3"].PutValue(0.3);

                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(60);
                cells["C4"].PutValue(1.2);

                // Apply a simple style to header row
                Style headerStyle = wb.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;

                StyleFlag flag = new StyleFlag { FontBold = true, CellShading = true };
                cells.CreateRange("A1:C1").ApplyStyle(headerStyle, flag);

                // Save the sample workbook
                wb.Save(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
