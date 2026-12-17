// Title: Load an Excel workbook from a URL stream, set XlsbSaveOptions compression to Level9, and save as .xlsb using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells download Excel file from a web URL and save with Level9 compression | How to use XlsbSaveOptions to set CompressionType to Level9 in Aspose.Cells | Saving a workbook loaded from HttpClient stream as a compressed .xlsb file | Example of loading Excel from network stream and applying maximum binary compression with Aspose.Cells | Aspose.Cells .NET code to fetch Excel via HttpClient and write to .xlsb with high compression
// Tags: Aspose.Cells XlsbSaveOptions Level9 compression | load workbook from HttpClient response stream | save workbook to .xlsb binary format | configure maximum compression for binary Excel files | C# network stream handling with Aspose.Cells

using System;
using System.IO;
using System.Net.Http;
using Aspose.Cells;

// The sample program uses HttpClient to download an Excel file from a specified URL, loads it into an Aspose.Cells Workbook directly from the response stream, configures XlsbSaveOptions with CompressionType set to OoxmlCompressionType.Level9 for maximum compression, and saves the workbook as a .xlsb file while handling directory creation and error reporting.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program <excel-url> <output-file.xlsb>");
            return;
        }

        string excelUrl = args[0];
        string outputPath = args[1];

        // Ensure the output directory exists
        try
        {
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
            return;
        }

        // Download the workbook from the network stream
        using (HttpClient httpClient = new HttpClient())
        {
            HttpResponseMessage response;
            try
            {
                response = httpClient.GetAsync(excelUrl).Result;
                response.EnsureSuccessStatusCode();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error downloading the file from '{excelUrl}': {ex.Message}");
                return;
            }

            using (Stream networkStream = response.Content.ReadAsStreamAsync().Result)
            {
                // Load the workbook from the stream
                Workbook workbook;
                try
                {
                    workbook = new Workbook(networkStream);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading workbook from stream: {ex.Message}");
                    return;
                }

                // Configure Xlsb save options with maximum compression (Level9)
                XlsbSaveOptions saveOptions = new XlsbSaveOptions
                {
                    CompressionType = OoxmlCompressionType.Level9
                };

                // Save the workbook to the specified file
                try
                {
                    workbook.Save(outputPath, saveOptions);
                    Console.WriteLine($"Workbook successfully saved to '{outputPath}' with compression Level9.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
                finally
                {
                    workbook.Dispose();
                }
            }
        }
    }
}
