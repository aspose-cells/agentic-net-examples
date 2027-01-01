// Title: Create a C# method to load an Excel workbook and export it as an HTML string with tooltips using Aspose.Cells
// Common Searches: C# Aspose.Cells export workbook to HTML with tooltips | How to enable AddTooltipText when saving Excel as HTML in Aspose.Cells | Generate HTML string from Excel file using Aspose.Cells without writing to disk | Aspose.Cells HtmlSaveOptions tooltip example for .NET | Convert Excel to HTML in memory stream C# Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions AddTooltipText | export Excel workbook to HTML string C# | in‑memory HTML conversion Aspose.Cells | cell tooltip generation in HTML export | load workbook and save as HTML Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The utility loads an Excel file into a Workbook, sets HtmlSaveOptions.AddTooltipText to true, saves the workbook to a MemoryStream, reads the stream, and returns the resulting HTML markup as a string.
    class Program
    {
        /// <param name="excelFilePath">Full path to the source Excel file.</param>
        /// <returns>HTML representation of the workbook.</returns>
        public static string LoadWorkbookAndExportHtml(string excelFilePath)
        {
            if (string.IsNullOrWhiteSpace(excelFilePath))
                throw new ArgumentException("Excel file path must be provided.", nameof(excelFilePath));

            if (!File.Exists(excelFilePath))
                throw new FileNotFoundException("The specified Excel file does not exist.", excelFilePath);

            // Load the workbook
            Workbook workbook = new Workbook(excelFilePath);

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Enable tooltip text for cells, comments, etc.
                AddTooltipText = true
            };

            // Save to a memory stream to capture the HTML string
            using (MemoryStream ms = new MemoryStream())
            {
                workbook.Save(ms, htmlOptions);
                ms.Position = 0; // Reset stream position for reading

                using (StreamReader reader = new StreamReader(ms))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        static void Main(string[] args)
        {
            try
            {
                // Determine the Excel file to process
                string excelPath;
                if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                {
                    excelPath = args[0];
                }
                else
                {
                    // Default sample file (ensure this file exists alongside the executable)
                    excelPath = "Sample.xlsx";
                }

                Console.WriteLine($"Loading workbook from: {excelPath}");
                string htmlContent = LoadWorkbookAndExportHtml(excelPath);

                // Output the HTML to console (truncated for readability)
                Console.WriteLine("=== HTML Output Start ===");
                Console.WriteLine(htmlContent.Length > 1000
                    ? htmlContent.Substring(0, 1000) + "\n... (truncated)"
                    : htmlContent);
                Console.WriteLine("=== HTML Output End ===");

                // Optionally, write the HTML to a file for verification
                string outputHtmlPath = Path.ChangeExtension(excelPath, ".html");
                File.WriteAllText(outputHtmlPath, htmlContent);
                Console.WriteLine($"Full HTML saved to: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
