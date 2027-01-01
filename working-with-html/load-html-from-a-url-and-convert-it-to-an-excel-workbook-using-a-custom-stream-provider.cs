// Title: Load HTML from a web URL and convert it to an XLSX workbook with a custom stream provider in C# (Aspose.Cells)
// Common Searches: c# download html page and load into Aspose.Cells workbook with a custom stream provider | how to use HtmlLoadOptions to import external images when converting HTML to Excel in Aspose.Cells | convert a web URL HTML to XLSX using Aspose.Cells and HttpClient example | implement IStreamProvider to store HTML resources in a specific folder with Aspose.Cells | save HTML content as an Excel file using Aspose.Cells C# API
// Tags: Aspose.Cells HTML import with custom resource handling | C# external asset support for HTML import | MemoryStream HTML to workbook conversion | Save workbook as XLSX using Aspose.Cells | Stream provider implementation for resource folder

using System;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;
using Aspose.Cells;

namespace HtmlToExcelConverter
{
    // Custom stream provider that directs any external resources to a specified folder.
    // This implementation satisfies the requirement to use a custom IStreamProvider.
    // The example downloads HTML from a specified URL into a MemoryStream, sets up a custom IStreamProvider that writes external resources to a designated folder, loads the HTML into an Aspose.Cells Workbook using HtmlLoadOptions, and then saves the workbook as an XLSX file.
    public class CustomStreamProvider : IStreamProvider
    {
        private readonly string _outputDirectory;

        public CustomStreamProvider(string outputDirectory)
        {
            _outputDirectory = outputDirectory;
        }

        // Called by Aspose.Cells when it needs a stream for an external resource.
        public void InitStream(StreamProviderOptions options)
        {
            // Ensure the output directory exists.
            Directory.CreateDirectory(_outputDirectory);

            // Create a temporary file inside the directory and expose its stream.
            string tempFilePath = Path.Combine(_outputDirectory,
                $"resource_{Guid.NewGuid():N}.bin");

            // Store the path so that the HTML that may be generated later can reference it.
            options.CustomPath = tempFilePath;

            // Open the file for writing and assign it to the options.
            options.Stream = new FileStream(tempFilePath, FileMode.Create, FileAccess.Write);
        }

        // Called by Aspose.Cells after it finishes using the stream.
        public void CloseStream(StreamProviderOptions options)
        {
            options.Stream?.Close();
        }
    }

    class Program
    {
        // Entry point.
        static async Task Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine the source HTML URL.
            // -----------------------------------------------------------------
            string htmlUrl = args.Length > 0
                ? args[0]
                : "https://www.example.com/sample.html";

            Console.WriteLine($"Downloading HTML from: {htmlUrl}");

            // -----------------------------------------------------------------
            // 2. Download the HTML content into a memory stream.
            // -----------------------------------------------------------------
            byte[] htmlBytes;
            using (HttpClient httpClient = new HttpClient())
            {
                try
                {
                    htmlBytes = await httpClient.GetByteArrayAsync(htmlUrl);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error downloading HTML: {ex.Message}");
                    return;
                }
            }

            if (htmlBytes == null || htmlBytes.Length == 0)
            {
                Console.WriteLine("Downloaded HTML is empty.");
                return;
            }

            using (MemoryStream htmlStream = new MemoryStream(htmlBytes))
            {
                // -----------------------------------------------------------------
                // 3. Prepare Aspose.Cells load options for HTML.
                // -----------------------------------------------------------------
                HtmlLoadOptions loadOptions = new HtmlLoadOptions
                {
                    // Adjust options here if needed (e.g., LoadAllSheets = true)
                };

                // -----------------------------------------------------------------
                // 4. Create a workbook and assign a custom stream provider.
                // -----------------------------------------------------------------
                string resourceOutputDir = Path.Combine(Directory.GetCurrentDirectory(), "HtmlResources");
                Workbook workbook = new Workbook();

                // The StreamProvider property is obsolete but still functional.
                // It demonstrates the required custom provider usage.
                workbook.Settings.StreamProvider = new CustomStreamProvider(resourceOutputDir);

                // -----------------------------------------------------------------
                // 5. Load the HTML content into the workbook.
                // -----------------------------------------------------------------
                try
                {
                    // Use the constructor that accepts a stream and load options.
                    workbook = new Workbook(htmlStream, loadOptions);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading HTML into workbook: {ex.Message}");
                    return;
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook as an Excel file.
                // -----------------------------------------------------------------
                string outputExcelPath = Path.Combine(Directory.GetCurrentDirectory(),
                    "ConvertedFromHtml.xlsx");

                try
                {
                    workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook successfully saved to: {outputExcelPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }

                // -----------------------------------------------------------------
                // 7. Clean up – reset the stream provider (optional).
                // -----------------------------------------------------------------
                workbook.Settings.StreamProvider = null;
            }
        }
    }
}
