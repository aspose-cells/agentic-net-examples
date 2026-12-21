// Title: Export an Excel workbook to HTML with external image files and preserve background pictures using Aspose.Cells for .NET (C#)
// Common Searches: c# aspocells export excel workbook to html without embedding images | how to keep worksheet background image when converting Excel to html using Aspose.Cells | aspocells HtmlSaveOptions ExportImagesAsBase64 false example | save excel as html with external resource folder aspocells c# | aspocells export workbook to html preserve grid lines and background picture
// Tags: HtmlSaveOptions ExportImagesAsBase64 false | Aspose.Cells external image resources folder | C# linked image files in HTML export | preserve worksheet background picture in HTML | export grid lines with Aspose.Cells HTML | Aspose.Cells HTML conversion with separate assets

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportExcelToHtmlWithExternalImages
{
    // The sample loads or creates an Excel workbook, configures HtmlSaveOptions to disable Base64 image embedding, ensures a dedicated resource folder for external assets, and saves the workbook as HTML. Images—including worksheet background pictures—are written as separate files linked from the HTML, while grid lines are retained for visual fidelity. The program also lists generated resource files and prints a snippet of the resulting HTML to confirm external image references.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output HTML
            string inputPath = "SampleWithBackground.xlsx";
            string outputHtmlPath = "Exported.html";

            // Folder where external resources (images, css, etc.) will be saved
            string resourceFolder = "Exported_files";

            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook. If the sample file does not exist we create
                //    one and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Demo";

                    // Add some data
                    ws.Cells["A1"].PutValue("Background Image Demo");
                    ws.Cells["A2"].PutValue("The worksheet contains sample data.");

                    // Save the sample workbook for future runs
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Configure HtmlSaveOptions to export images as external files.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export the whole workbook (set to true to export only the active sheet)
                    ExportActiveWorksheetOnly = false,

                    // Do NOT embed images as Base64 – they will be saved as separate files
                    ExportImagesAsBase64 = false,

                    // Keep grid lines for visual fidelity
                    ExportGridLines = true
                };

                // Ensure the resource folder exists (Aspose will create it if missing,
                // but we create it beforehand to have a clean state)
                if (Directory.Exists(resourceFolder))
                {
                    // Clean previous files
                    foreach (var file in Directory.GetFiles(resourceFolder))
                        File.Delete(file);
                }
                else
                {
                    Directory.CreateDirectory(resourceFolder);
                }

                // -----------------------------------------------------------------
                // 3. Save the workbook as HTML using the configured options.
                // -----------------------------------------------------------------
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML file \"{outputHtmlPath}\".");

                // -----------------------------------------------------------------
                // 4. List the generated external resources so the user can verify
                //    that images (if any) are linked.
                // -----------------------------------------------------------------
                Console.WriteLine("\nExternal resources generated:");
                if (Directory.Exists(resourceFolder))
                {
                    string[] files = Directory.GetFiles(resourceFolder);
                    foreach (string file in files)
                    {
                        Console.WriteLine($" - {Path.GetFileName(file)}");
                    }
                }
                else
                {
                    Console.WriteLine("No external resource folder was created.");
                }

                // -----------------------------------------------------------------
                // 5. Show a short snippet of the resulting HTML to confirm that
                //    image references are external (i.e., <img src="Exported_files/...">).
                // -----------------------------------------------------------------
                Console.WriteLine("\nSnippet of generated HTML (first 10 lines):");
                if (File.Exists(outputHtmlPath))
                {
                    string[] htmlLines = File.ReadAllLines(outputHtmlPath);
                    for (int i = 0; i < Math.Min(10, htmlLines.Length); i++)
                    {
                        Console.WriteLine(htmlLines[i]);
                    }
                }
                else
                {
                    Console.WriteLine("HTML file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
