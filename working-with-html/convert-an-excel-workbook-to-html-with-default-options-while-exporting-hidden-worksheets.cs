// Title: Export an Excel workbook to HTML with hidden worksheets using Aspose.Cells for .NET
// Common Searches: how to export hidden worksheets to HTML using Aspose.Cells C# | Aspose.Cells convert .xlsx to .html including hidden sheets | C# HtmlSaveOptions ExportHiddenWorksheet property example | save Excel workbook as HTML with default settings Aspose.Cells | Aspose.Cells export hidden worksheet to HTML without losing data
// Tags: Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet | C# Excel to HTML conversion Aspose.Cells | export hidden worksheets Aspose.Cells HTML | default HTML export settings Aspose.Cells | convert .xlsx to .html Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample loads an Excel workbook (creating one with a hidden sheet if needed), sets HtmlSaveOptions.ExportHiddenWorksheet to true, and saves the file as HTML using Aspose.Cells for .NET with default export options.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputFile = "sample.xlsx";
            string outputFile = "sample.html";

            // Ensure the input workbook exists; if not, create a sample workbook with a hidden worksheet
            if (!File.Exists(inputFile))
            {
                CreateSampleWorkbook(inputFile);
                Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputFile)}'.");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export hidden worksheets (default is true, set explicitly for clarity)
                    ExportHiddenWorksheet = true,

                    // Use default options for everything else
                    // (you can customize other properties here if needed)
                };

                // Save the workbook as HTML
                workbook.Save(outputFile, htmlOptions);

                Console.WriteLine($"Workbook successfully converted to HTML at '{Path.GetFullPath(outputFile)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            // Create a new workbook
            Workbook wb = new Workbook();

            // Access the default first worksheet and add some data
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "VisibleSheet";
            ws1.Cells["A1"].PutValue("This is a visible worksheet.");
            ws1.Cells["A2"].PutValue(DateTime.Now);

            // Add a second worksheet and hide it
            int hiddenSheetIndex = wb.Worksheets.Add();
            Worksheet ws2 = wb.Worksheets[hiddenSheetIndex];
            ws2.Name = "HiddenSheet";
            ws2.Cells["A1"].PutValue("This worksheet is hidden.");
            ws2.IsVisible = false; // Hide the worksheet

            // Save the workbook
            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}
