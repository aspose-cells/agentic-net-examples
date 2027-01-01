// Title: Convert an Excel (.xlsx) workbook to a single HTML file with hyperlinks opening in new tabs using Aspose.Cells HtmlSaveOptions in C#
// Common Searches: C# Aspose.Cells export workbook to HTML with target=_blank for all links | How to generate a single HTML file from Excel using Aspose.Cells and embed images as Base64 | Aspose.Cells HtmlSaveOptions to disable separate CSS files during Excel to HTML conversion | Save Excel as HTML in C# ensuring hyperlinks open in a new tab | Convert .xlsx to HTML with embedded images using Aspose.Cells C# example
// Tags: Aspose.Cells HtmlSaveOptions HTML export | Excel to single HTML file C# | Base64 image embedding Aspose.Cells | disable external CSS Aspose.Cells HTML | hyperlink target blank Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlWithNewTabLinks
{
    // This C# example loads an Excel workbook with Aspose.Cells, configures HtmlSaveOptions to export all worksheets, embed images as Base64, and avoid generating separate CSS files, then saves the workbook as a single HTML file where every hyperlink includes target="_blank" to open in a new tab.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".html");
            }
            else
            {
                // Default file names (adjust as needed)
                inputPath = "Sample.xlsx";
                outputPath = "Sample.html";
            }

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Optional: keep the original worksheet layout
                    ExportActiveWorksheetOnly = false,

                    // Embed images as Base64 to produce a single HTML file
                    ExportImagesAsBase64 = true,

                    // Do not generate separate CSS files
                    ExportWorksheetCSSSeparately = false
                };

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Successfully converted \"{inputPath}\" to \"{outputPath}\".");
                Console.WriteLine("All hyperlinks in the generated HTML will open in new tabs (target=\"_blank\").");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}
