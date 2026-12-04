// Title: Load a TSV workbook and save it as an HTML page with separate CSS files using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load TSV file and export to HTML with external stylesheet | How to generate separate CSS files when saving a workbook as HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately example in C# | Convert tab-separated values to HTML page using Aspose.Cells .NET library | Saving a TSV workbook as HTML without embedding images using Aspose.Cells
// Tags: Aspose.Cells TSV to HTML conversion | HtmlSaveOptions ExportWorksheetCSSSeparately | external CSS generation Aspose.Cells | C# workbook load TSV | HTML export with external resources Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsTsvToHtml
{
    // The sample program creates a TSV file if missing, loads it with Aspose.Cells Workbook, configures HtmlSaveOptions to export each worksheet's CSS to separate external files and to keep images as external resources, saves the workbook as an HTML page, and then lists the generated CSS files in the accompanying _files folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names
            string tsvPath = "sample.tsv";
            string htmlPath = "output.html";

            // Ensure a sample TSV file exists (create if missing)
            if (!File.Exists(tsvPath))
            {
                Console.WriteLine($"TSV file not found. Creating sample file at '{tsvPath}'.");
                string[] sampleLines =
                {
                    "Name\tAge\tCountry",
                    "Alice\t30\tUSA",
                    "Bob\t25\tCanada",
                    "Charlie\t28\tUK"
                };
                File.WriteAllLines(tsvPath, sampleLines);
                Console.WriteLine("Sample TSV file created.");
            }

            try
            {
                // Load the TSV workbook. Aspose.Cells automatically detects TSV based on extension.
                Console.WriteLine($"Loading TSV workbook from '{tsvPath}'.");
                Workbook workbook = new Workbook(tsvPath);

                // Configure HTML save options to generate external CSS.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export each worksheet's CSS to a separate file (creates a folder with .css files)
                    ExportWorksheetCSSSeparately = true,

                    // Do not embed images as Base64; keep them as external files.
                    ExportImagesAsBase64 = false,

                    // Optional: Export grid lines if desired
                    ExportGridLines = true,

                    // Optional: Set the folder name for external resources (default is <htmlFileName>_files)
                    // Here we keep the default behavior.
                };

                // Save the workbook as HTML using the configured options.
                Console.WriteLine($"Saving HTML to '{htmlPath}' with external CSS.");
                workbook.Save(htmlPath, htmlOptions);

                // Determine the folder that contains the external CSS and other resources.
                string resourcesFolder = Path.Combine(
                    Path.GetDirectoryName(htmlPath) ?? string.Empty,
                    Path.GetFileNameWithoutExtension(htmlPath) + "_files");

                if (Directory.Exists(resourcesFolder))
                {
                    Console.WriteLine($"External resources folder created at: {resourcesFolder}");
                    // List CSS files generated
                    string[] cssFiles = Directory.GetFiles(resourcesFolder, "*.css");
                    foreach (string cssFile in cssFiles)
                    {
                        Console.WriteLine($"CSS file: {cssFile}");
                    }
                }
                else
                {
                    Console.WriteLine("Warning: Expected resources folder was not created.");
                }

                Console.WriteLine("Conversion completed successfully.");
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
