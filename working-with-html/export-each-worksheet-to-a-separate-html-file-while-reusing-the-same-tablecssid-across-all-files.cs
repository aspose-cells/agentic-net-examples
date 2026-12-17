// Title: Export each Excel worksheet to a separate HTML file with a shared TableCssId using Aspose.Cells for .NET
// Common Searches: C# code to export each sheet of an Excel file to separate HTML pages with Aspose.Cells | Reuse a single TableCssId for all HTML files generated from workbook worksheets | Batch HTML conversion of Excel worksheets while preserving consistent table styling | Generate individual HTML files per worksheet with shared CSS identifier in .NET | Example of exporting only the active worksheet to HTML using Aspose.Cells
// Tags: export worksheet to html Aspose.Cells | shared TableCssId across html exports | HtmlSaveOptions ExportActiveWorksheetOnly C# | sanitize worksheet name for file output | batch export excel sheets to html .net | consistent table CSS id in multiple html files

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetsToHtml
{
    // The sample loads an Excel workbook, defines a constant TableCssId, then loops through all worksheets. For each sheet it activates the worksheet, configures HtmlSaveOptions to export only the active sheet, applies the shared TableCssId, embeds images as Base64, and preserves grid lines. The worksheet name is sanitized and used to build a unique HTML file name, resulting in separate HTML files for each sheet that share the same CSS table identifier.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine the source workbook path.
            // -----------------------------------------------------------------
            string sourcePath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                sourcePath = args[0];
            }
            else
            {
                // Default file name – change as needed.
                sourcePath = "input.xlsx";
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Error: Workbook file '{sourcePath}' not found.");
                    return;
                }
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook.
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Prepare a shared TableCssId that will be used for every HTML file.
            // -----------------------------------------------------------------
            const string sharedTableCssId = "shared-table-style";

            // -----------------------------------------------------------------
            // 4. Iterate through each worksheet and export it.
            // -----------------------------------------------------------------
            int sheetCount = workbook.Worksheets.Count;
            for (int i = 0; i < sheetCount; i++)
            {
                // Activate the current worksheet so that HtmlSaveOptions can target it.
                workbook.Worksheets.ActiveSheetIndex = i;

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export only the active worksheet.
                    ExportActiveWorksheetOnly = true,

                    // Use the same TableCssId for all worksheets.
                    TableCssId = sharedTableCssId,

                    // Optional: keep the generated HTML tidy.
                    ExportImagesAsBase64 = true,
                    ExportGridLines = true
                };

                // Build the output file name.
                string sheetName = workbook.Worksheets[i].Name;
                // Sanitize sheet name for file system usage.
                foreach (char c in Path.GetInvalidFileNameChars())
                {
                    sheetName = sheetName.Replace(c, '_');
                }
                string outputFileName = $"{Path.GetFileNameWithoutExtension(sourcePath)}_{sheetName}.html";

                try
                {
                    workbook.Save(outputFileName, htmlOptions);
                    Console.WriteLine($"Worksheet '{workbook.Worksheets[i].Name}' exported to '{outputFileName}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to export worksheet '{workbook.Worksheets[i].Name}': {ex.Message}");
                }
            }

            Console.WriteLine("Export operation completed.");
        }
    }
}
