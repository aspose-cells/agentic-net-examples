// Title: Convert HTML to Excel (XLSX) and write directly to Azure Blob storage using Aspose.Cells IStreamProvider in C#
// Common Searches: C# Aspose.Cells save workbook to Azure Blob using custom IStreamProvider | How to convert an HTML file to Excel and upload to Azure Blob storage with Aspose.Cells | Using IStreamProvider to stream XLSX output directly to cloud storage in .NET | Aspose.Cells load HTML and write Excel file to Azure Blob without temporary file | Example of Azure Blob stream provider for Aspose.Cells workbook saving
// Tags: Aspose.Cells IStreamProvider Azure Blob integration | HTML to XLSX conversion using Aspose.Cells | stream Excel file to cloud storage C# | C# implementation of IStreamProvider for Excel output | write XLSX directly to Azure Blob with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.WebExtensions;
using Aspose.Cells.LowCode;

namespace HtmlToExcelWithCloudStream
{
    // Custom stream provider that writes to a local file (simulating cloud storage)
    // The sample defines an AzureBlobStreamProvider that implements Aspose.Cells.IStreamProvider to create a writable stream (simulating Azure Blob storage). It loads an HTML file into a Workbook, assigns the custom stream provider to the workbook settings, and saves the workbook as XLSX. The filename supplied to Save is ignored; the output is written directly to the provided cloud stream.
    public class AzureBlobStreamProvider : IStreamProvider
    {
        private readonly string _outputFilePath;

        public AzureBlobStreamProvider(string outputFilePath)
        {
            _outputFilePath = outputFilePath ?? throw new ArgumentNullException(nameof(outputFilePath));
        }

        // Called by Aspose.Cells before writing data
        public void InitStream(StreamProviderOptions options)
        {
            try
            {
                // Ensure the directory exists
                string directory = Path.GetDirectoryName(_outputFilePath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Open a writable file stream (overwrites if exists)
                Stream fileStream = new FileStream(_outputFilePath, FileMode.Create, FileAccess.Write, FileShare.None);
                options.Stream = fileStream;
                options.ResourceLoadingType = ResourceLoadingType.UserProvided;
                options.CustomPath = _outputFilePath; // optional custom path
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error initializing stream for '{_outputFilePath}': {ex.Message}");
                throw;
            }
        }

        // Called by Aspose.Cells after writing is finished
        public void CloseStream(StreamProviderOptions options)
        {
            try
            {
                if (options?.Stream != null)
                {
                    options.Stream.Flush();
                    options.Stream.Dispose();
                    Console.WriteLine($"File '{_outputFilePath}' has been saved successfully.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error closing stream for '{_outputFilePath}': {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // -------------------- Configuration --------------------
            const string htmlInputPath = "sample.html";

            // Output file path (simulating Azure Blob storage)
            string outputFilePath = Environment.GetEnvironmentVariable("OUTPUT_EXCEL_PATH");
            if (string.IsNullOrWhiteSpace(outputFilePath))
            {
                // Fallback to a default local path if environment variable is not set
                outputFilePath = Path.Combine(Environment.CurrentDirectory, "output.xlsx");
            }

            if (!File.Exists(htmlInputPath))
            {
                Console.WriteLine($"Error: HTML input file '{htmlInputPath}' not found.");
                return;
            }

            try
            {
                // -------------------- Load HTML into Workbook --------------------
                Console.WriteLine("Loading HTML file into Aspose.Cells workbook...");
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(htmlInputPath, loadOptions);

                // -------------------- Set up custom stream provider --------------------
                Console.WriteLine("Configuring custom stream provider...");
                IStreamProvider fileProvider = new AzureBlobStreamProvider(outputFilePath);
                workbook.Settings.StreamProvider = fileProvider; // Obsolete but functional

                // -------------------- Save workbook as Excel (XLSX) --------------------
                Console.WriteLine("Saving workbook as XLSX using the custom stream provider...");
                workbook.Save("ignored.xlsx", SaveFormat.Xlsx); // filename ignored when using provider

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
