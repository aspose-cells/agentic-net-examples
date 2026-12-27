using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfAConversion
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Path to the source XLS workbook (required)
        ///   2. Path for the output PDF/A‑1b file (required)
        ///   3. URL of an external PDF/A validator service (optional)
        /// Example:
        ///   dotnet run input.xls output.pdf https://example.com/validate
        /// </summary>
        static async Task Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPdfAConversion <input.xls> <output.pdf> [validatorUrl]");
                return;
            }

            string inputXlsPath = args[0];
            string outputPdfPath = args[1];
            string validatorUrl = args.Length >= 3 ? args[2] : null;

            if (!File.Exists(inputXlsPath))
            {
                Console.WriteLine($"Error: Input file \"{inputXlsPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the XLS workbook
                Workbook workbook = new Workbook(inputXlsPath);

                // Configure PDF save options for PDF/A‑1b compliance
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set the compliance level to PDF/A‑1b
                    Compliance = PdfCompliance.PdfA1b,

                    // Optional: keep each worksheet on a separate page
                    OnePagePerSheet = false,

                    // Optional: embed all fonts (required for PDF/A)
                    EmbedStandardWindowsFonts = true
                };

                // Save the workbook as PDF/A‑1b
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Successfully saved PDF/A‑1b file to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during conversion: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
                return;
            }

            // If a validator URL is supplied, upload the PDF for external validation
            if (!string.IsNullOrWhiteSpace(validatorUrl))
            {
                try
                {
                    string validationResult = await ValidatePdfAAsync(outputPdfPath, validatorUrl);
                    Console.WriteLine("External validation result:");
                    Console.WriteLine(validationResult);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during external validation: {ex.Message}");
                    Console.WriteLine(ex.StackTrace);
                }
            }
            else
            {
                Console.WriteLine("No validator URL provided; skipping external validation.");
            }
        }

        /// <summary>
        /// Sends the generated PDF file to an external PDF/A validator service.
        /// The service is expected to accept a multipart/form‑data POST request with a file field named "file".
        /// The method returns the raw response body as a string.
        /// </summary>
        /// <param name="pdfPath">Full path to the PDF file to validate.</param>
        /// <param name="validatorUrl">Endpoint URL of the validator service.</param>
        /// <returns>Response content from the validator.</returns>
        private static async Task<string> ValidatePdfAAsync(string pdfPath, string validatorUrl)
        {
            if (!File.Exists(pdfPath))
                throw new FileNotFoundException($"PDF file not found at \"{pdfPath}\".");

            using (HttpClient client = new HttpClient())
            using (MultipartFormDataContent multipart = new MultipartFormDataContent())
            using (FileStream fileStream = new FileStream(pdfPath, FileMode.Open, FileAccess.Read))
            {
                var fileContent = new StreamContent(fileStream);
                fileContent.Headers.ContentType = MediaTypeHeaderValue.Parse("application/pdf");
                multipart.Add(fileContent, "file", Path.GetFileName(pdfPath));

                HttpResponseMessage response = await client.PostAsync(validatorUrl, multipart);
                response.EnsureSuccessStatusCode();

                string responseBody = await response.Content.ReadAsStringAsync();
                return responseBody;
            }
        }
    }
}