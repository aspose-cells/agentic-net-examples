// Title: Export an Excel workbook to HTML with a custom CSS folder using Aspose.Cells for .NET (C#)
// Common Searches: c# export excel to html with custom css folder Aspose.Cells | Aspose.Cells HtmlSaveOptions set attached files directory example | how to create css folder automatically when saving workbook as html using Aspose.Cells | save workbook as html with separate css files Aspose.Cells C# | ensure output directory exists before Aspose.Cells html export
// Tags: Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately | Aspose.Cells AttachedFilesDirectory property | c# create folder if not exists before saving | excel to html external css files Aspose.Cells | save workbook as html with custom assets folder

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorkbookToHtmlWithCustomCss
{
    // The sample loads an Excel file, configures HtmlSaveOptions to export each worksheet's CSS to separate files and keep images external, creates a designated CSS folder relative to the HTML output if it does not exist, assigns this folder to the AttachedFilesDirectory property, and saves the workbook as HTML so that all CSS and image assets are stored in the custom folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths (adjust as needed)
            string inputFile = "input.xlsx";                     // source workbook
            string outputHtml = "output.html";                   // resulting HTML file
            string cssFolderName = "custom_css";                // desired CSS folder name (relative to HTML)

            try
            {
                // Verify input file exists
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Prepare HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export each worksheet's CSS to a separate file
                    ExportWorksheetCSSSeparately = true,

                    // Keep images as separate files instead of Base64 (easier to see the CSS effect)
                    ExportImagesAsBase64 = false
                };

                // Determine the absolute path of the CSS folder and ensure it exists
                string outputDirectory = Path.GetDirectoryName(Path.GetFullPath(outputHtml)) ?? Directory.GetCurrentDirectory();
                string cssFolderPath = Path.Combine(outputDirectory, cssFolderName);
                if (!Directory.Exists(cssFolderPath))
                {
                    Directory.CreateDirectory(cssFolderPath);
                    Console.WriteLine($"Created CSS folder at \"{cssFolderPath}\".");
                }

                // Set the folder where attached files (CSS, images) will be saved.
                // HtmlSaveOptions does not expose a direct CssFolderName property in older versions,
                // so we use the generic AttachedFilesDirectory property to achieve the same effect.
                htmlOptions.AttachedFilesDirectory = cssFolderPath;

                // Save the workbook as HTML using the configured options
                workbook.Save(outputHtml, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML: \"{outputHtml}\"");
                Console.WriteLine($"CSS and related files are stored in: \"{cssFolderPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
