// Title: Export Excel workbook to HTML with external resources using a custom IStreamProvider in C# (Aspose.Cells)
// Common Searches: c# aspnet export excel workbook to html and store images in a separate folder using Aspose.Cells | how to use Aspose.Cells IStreamProvider to write HTML resources to a custom directory | Aspose.Cells HtmlSaveOptions custom stream provider example for saving external CSS files | save excel as html with external resources using Aspose.Cells .NET | C# code to export workbook to html with custom resource path Aspose.Cells
// Tags: Aspose.Cells custom IStreamProvider for HTML export | HTML export external resources folder Aspose.Cells | C# HtmlSaveOptions StreamProvider usage | export workbook to HTML with images and CSS Aspose.Cells | save Excel as HTML with custom resource path

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsHtmlExport
{
    // Custom stream provider that writes external HTML resources (sheets, images, CSS) to a specified folder.
    // The sample loads an Excel file with Aspose.Cells, creates a folder for external HTML resources, configures HtmlSaveOptions to use a custom IStreamProvider that writes each resource (sheets, images, CSS) to the specified folder, and saves the workbook as an HTML file.
    public class CustomHtmlStreamProvider : IStreamProvider
    {
        private readonly string _outputRoot;

        public CustomHtmlStreamProvider(string outputRoot)
        {
            _outputRoot = outputRoot ?? throw new ArgumentNullException(nameof(outputRoot));
        }

        // Called by Aspose.Cells before writing each external resource.
        public void InitStream(StreamProviderOptions options)
        {
            if (options == null) throw new ArgumentNullException(nameof(options));

            // Determine the relative path that Aspose.Cells wants to use.
            // Prefer a user‑defined CustomPath; otherwise fall back to the default path.
            string relativePath = !string.IsNullOrEmpty(options.CustomPath)
                ? options.CustomPath
                : options.DefaultPath;

            // Combine with the root folder and ensure the directory exists.
            string fullPath = Path.Combine(_outputRoot, relativePath);
            string directory = Path.GetDirectoryName(fullPath);
            if (!string.IsNullOrEmpty(directory))
            {
                Directory.CreateDirectory(directory);
            }

            // Provide a writable stream for Aspose.Cells to write the resource.
            options.Stream = new FileStream(fullPath, FileMode.Create, FileAccess.Write);
        }

        // Called by Aspose.Cells after the resource has been written.
        public void CloseStream(StreamProviderOptions options)
        {
            if (options?.Stream != null)
            {
                options.Stream.Close();
                options.Stream = null;
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file – adjust the path as needed or pass via command line.
            string inputExcelPath = args.Length > 0 ? args[0] : "sample.xlsx";

            // Output HTML file.
            string outputHtmlPath = "output.html";

            // Folder where external resources (sheets, images, CSS) will be stored.
            string resourcesFolder = "html_resources";

            try
            {
                // Verify the input file exists.
                if (!File.Exists(inputExcelPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputExcelPath}\" does not exist.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputExcelPath);
                Console.WriteLine($"Workbook \"{inputExcelPath}\" loaded successfully.");

                // Ensure the resources folder exists.
                Directory.CreateDirectory(resourcesFolder);

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export the whole workbook (set to true to export only the active sheet).
                    ExportActiveWorksheetOnly = false,

                    // Use the custom stream provider for external resources.
                    StreamProvider = new CustomHtmlStreamProvider(resourcesFolder)
                };

                // Save the workbook as HTML.
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"HTML export completed. Main file: \"{outputHtmlPath}\"");
                Console.WriteLine($"External resources saved under: \"{resourcesFolder}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
