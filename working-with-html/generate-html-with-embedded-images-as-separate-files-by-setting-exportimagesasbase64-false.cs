// Title: Generate HTML from an Excel workbook with external image files using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells export Excel to HTML with images saved as separate files C# | How to disable base64 image embedding when saving a workbook as HTML using Aspose.Cells | C# HtmlSaveOptions ExportImagesAsBase64 false example for Excel to HTML conversion | Save .xlsx as HTML and get a _files folder containing images with Aspose.Cells | Aspose.Cells HTML export external resources folder C# tutorial
// Tags: Aspose.Cells HTML export external resources | C# workbook to HTML without embedded images | Separate image files generation with Aspose.Cells | HtmlSaveOptions configuration for external images | Excel to HTML conversion with resource folder

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample loads a .xlsx workbook, sets HtmlSaveOptions.ExportImagesAsBase64 to false so that images are written as separate files, and saves the workbook as HTML. Aspose.Cells creates a companion <html>_files folder that holds the generated image, CSS, and other resources, and the program lists any created image files while handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file.
            // Change this path to point to an existing .xlsx file on your machine.
            string inputFile = "Sample.xlsx";

            // Path for the generated HTML file.
            string outputHtml = "Sample.html";

            // Determine the folder where external resources will be saved.
            // If the HTML file is in the current directory, use the current directory.
            string outputFolder = Path.GetDirectoryName(Path.GetFullPath(outputHtml)) ?? Directory.GetCurrentDirectory();

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // When false, images are saved as separate files instead of being embedded as Base64 strings.
                    ExportImagesAsBase64 = false,

                    // Export the whole workbook (all worksheets). Set to true to export only the active sheet.
                    ExportActiveWorksheetOnly = false,

                    // Export grid lines (set to false if you don't want them).
                    ExportGridLines = true
                };

                // Save the workbook as HTML.
                workbook.Save(outputHtml, htmlOptions);

                // Inform the user where the resources were saved.
                string resourcesFolder = Path.Combine(outputFolder,
                    Path.GetFileNameWithoutExtension(outputHtml) + "_files");
                Console.WriteLine($"HTML file saved to: {Path.GetFullPath(outputHtml)}");
                Console.WriteLine($"External resources (images, CSS, etc.) saved to: {resourcesFolder}");

                // List the generated image files (if any).
                if (Directory.Exists(resourcesFolder))
                {
                    string[] imageFiles = Directory.GetFiles(resourcesFolder, "*.*", SearchOption.TopDirectoryOnly);
                    if (imageFiles.Length > 0)
                    {
                        Console.WriteLine("Generated image files:");
                        foreach (string img in imageFiles)
                        {
                            Console.WriteLine("  " + Path.GetFileName(img));
                        }
                    }
                    else
                    {
                        Console.WriteLine("No image files were generated.");
                    }
                }
                else
                {
                    Console.WriteLine("Resources folder was not created. This may indicate that the workbook contained no images.");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred during the HTML export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
