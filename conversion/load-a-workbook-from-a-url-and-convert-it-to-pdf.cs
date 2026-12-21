// Title: Download an Excel workbook from a URL and convert it to PDF with Aspose.Cells in C#
// Common Searches: C# download Excel file from HTTP URL and convert to PDF using Aspose.Cells | Aspose.Cells load workbook from stream and save as PDF without saving the Excel file locally | How to use HttpClient with Aspose.Cells to convert an online Excel workbook to PDF in .NET | Convert Excel workbook from remote URL to PDF in C# using Aspose.Cells SaveFormat.Pdf
// Tags: Aspose.Cells download workbook via HttpClient | load workbook from stream Aspose.Cells | save workbook as PDF SaveFormat.Pdf | C# Excel to PDF conversion from URL | Aspose.Cells PDF conversion without intermediate file

using System;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;
using Aspose.Cells;

namespace AsposeCellsPdfConversion
{
    // The example downloads an Excel file from a public URL using HttpClient, loads it into an Aspose.Cells Workbook from the response stream, and directly saves the workbook as a PDF with SaveFormat.Pdf, all in C# with console logging and error handling.
    class Program
    {
        // Sample Excel file hosted publicly (Aspose.Cells GitHub repository)
        private const string ExcelFileUrl = "https://github.com/aspose-cells/Aspose.Cells-for-.NET/raw/master/Examples/Data/Book1.xlsx";
        private const string OutputPdfPath = "ConvertedWorkbook.pdf";

        static async Task Main(string[] args)
        {
            try
            {
                Console.WriteLine("Starting download of Excel workbook from URL...");
                using (HttpClient httpClient = new HttpClient())
                {
                    HttpResponseMessage response = await httpClient.GetAsync(ExcelFileUrl);
                    if (!response.IsSuccessStatusCode)
                    {
                        Console.Error.WriteLine($"Failed to download file. HTTP status: {response.StatusCode}");
                        return;
                    }

                    using (Stream excelStream = await response.Content.ReadAsStreamAsync())
                    {
                        Console.WriteLine("Download completed. Loading workbook into Aspose.Cells...");
                        // Load the workbook from the downloaded stream
                        Workbook workbook = new Workbook(excelStream);

                        Console.WriteLine("Workbook loaded successfully. Converting to PDF...");
                        // Save the workbook as PDF
                        workbook.Save(OutputPdfPath, SaveFormat.Pdf);

                        Console.WriteLine($"PDF conversion completed. File saved to: {Path.GetFullPath(OutputPdfPath)}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the conversion process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
