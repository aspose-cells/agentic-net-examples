// Title: Download an Excel workbook from a URL and convert it to CSV using Aspose.Cells for .NET
// Common Searches: C# download Excel file from HTTP URL and save as CSV with Aspose.Cells | Aspose.Cells convert remote workbook stream to CSV in .NET | How to load Excel workbook from cloud storage into Aspose.Cells and export CSV | Using HttpClient to fetch Excel and convert to CSV with Aspose.Cells C# | Programmatically convert online Excel file to CSV using Aspose.Cells library
// Tags: Aspose.Cells download workbook stream | Workbook.Save CSV format | HttpClient fetch Excel for Aspose | C# remote Excel to CSV conversion | Aspose.Cells load from stream

using System;
using System.IO;
using System.Net.Http;
using Aspose.Cells;

namespace AsposeCellsCsvConverter
{
    // A C# console app that accepts a workbook URL and an output path, downloads the Excel file via HttpClient, loads it into an Aspose.Cells Workbook from the response stream, and saves the content as a CSV file using SaveFormat.Csv.
    class Program
    {
        static void Main(string[] args)
        {
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsCsvConverter <WorkbookUrl> <OutputCsvPath>");
                return;
            }

            string workbookUrl = args[0];
            string outputCsvPath = args[1];

            try
            {
                // Download the workbook from the provided URL
                using (HttpClient httpClient = new HttpClient())
                {
                    Console.WriteLine($"Downloading workbook from: {workbookUrl}");
                    HttpResponseMessage response = httpClient.GetAsync(workbookUrl).Result;
                    response.EnsureSuccessStatusCode();

                    using (Stream workbookStream = response.Content.ReadAsStreamAsync().Result)
                    {
                        // Load the workbook from the stream
                        Console.WriteLine("Loading workbook into Aspose.Cells...");
                        Workbook workbook = new Workbook(workbookStream);

                        // Save the workbook as CSV
                        Console.WriteLine($"Saving workbook as CSV to: {outputCsvPath}");
                        workbook.Save(outputCsvPath, SaveFormat.Csv);

                        // Clean up
                        workbook.Dispose();
                    }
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
