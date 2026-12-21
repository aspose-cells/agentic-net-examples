// Title: Convert an Excel workbook to HTML with best‑fit layout and include hidden worksheets using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export hidden worksheets to HTML with best fit layout | How to save an Excel file as HTML while preserving hidden sheets using Aspose.Cells | C# HtmlSaveOptions PresentationPreference best fit example | Convert .xlsx to .html including hidden worksheets with Aspose.Cells | Generate HTML from an Excel workbook and export hidden sheets in .NET
// Tags: HtmlSaveOptions PresentationPreference bestfit | ExportHiddenWorksheet option | Excel to HTML conversion Aspose.Cells | Include hidden worksheets in HTML export | C# Aspose.Cells HTML export settings

using System;
using Aspose.Cells;

namespace ExcelToHtmlConversion
{
    // The sample loads an existing workbook or creates one with a visible and a hidden sheet, configures HtmlSaveOptions to enable PresentationPreference (best‑fit) and ExportHiddenWorksheet, then saves the workbook as an HTML file that includes all worksheets.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "output.html";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a sample workbook
                if (System.IO.File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");

                    workbook = new Workbook();
                    Worksheet sheet1 = workbook.Worksheets[0];
                    sheet1.Name = "VisibleSheet";
                    sheet1.Cells["A1"].PutValue("This sheet is visible.");

                    // Add a hidden worksheet
                    int hiddenIndex = workbook.Worksheets.Add();
                    Worksheet hiddenSheet = workbook.Worksheets[hiddenIndex];
                    hiddenSheet.Name = "HiddenSheet";
                    hiddenSheet.Cells["A1"].PutValue("This sheet is hidden.");
                    hiddenSheet.IsVisible = false; // Mark as hidden
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Enable best‑fit presentation (more beautiful layout)
                    PresentationPreference = true,

                    // Export hidden worksheets as part of the HTML output
                    ExportHiddenWorksheet = true,

                    // Optional: keep the original sheet names in the HTML file
                    ExportActiveWorksheetOnly = false
                };

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully converted to HTML and saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
