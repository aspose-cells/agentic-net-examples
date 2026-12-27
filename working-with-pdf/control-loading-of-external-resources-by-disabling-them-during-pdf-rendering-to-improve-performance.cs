using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsExternalResourceControl
{
    // Custom stream provider that disables loading of any external resource.
    // It supplies an empty stream for every request, effectively skipping the resource.
    public class NullStreamProvider : IStreamProvider
    {
        // Initializes the stream for a requested resource.
        public void InitStream(StreamProviderOptions options)
        {
            // Provide an empty (null) stream and indicate that the resource is user‑provided.
            options.Stream = Stream.Null;
            options.ResourceLoadingType = ResourceLoadingType.UserProvided;
        }

        // Closes the stream after the resource has been processed.
        public void CloseStream(StreamProviderOptions options)
        {
            // No action needed for the null stream.
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for the sample files (adjust as needed)
                const string workbookPath = "SampleWithExternalImage.xlsx";
                const string externalImagePath = "example.jpg";
                const string pdfNormalPath = "Output_Normal.pdf";
                const string pdfDisabledPath = "Output_Disabled.pdf";

                // -----------------------------------------------------------------
                // 1. Create a sample workbook that references an external image.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Add some data
                sheet.Cells["A1"].PutValue("External Resource Loading Demo");
                sheet.Cells["A2"].PutValue(DateTime.Now);

                // If an external image file exists, add it as a picture shape.
                // The picture is linked to the file path, not embedded.
                if (File.Exists(externalImagePath))
                {
                    // Add picture using the external file path (linked, not embedded)
                    sheet.Pictures.Add(2, 0, externalImagePath);
                    Console.WriteLine($"Added external picture reference: {externalImagePath}");
                }
                else
                {
                    Console.WriteLine($"Warning: External image '{externalImagePath}' not found. The demo will continue without a picture.");
                }

                // Save the workbook to disk (optional, just for inspection)
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'.");

                // --------------------------------------------------------------
                // 2. Render PDF with default behavior (external resources loaded).
                // --------------------------------------------------------------
                Stopwatch sw = new Stopwatch();
                sw.Start();

                PdfSaveOptions defaultPdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };

                workbook.Save(pdfNormalPath, defaultPdfOptions);
                sw.Stop();
                Console.WriteLine($"PDF saved with default resource loading: '{pdfNormalPath}'");
                Console.WriteLine($"Time elapsed (default): {sw.ElapsedMilliseconds} ms");

                // --------------------------------------------------------------
                // 3. Disable external resource loading via a custom StreamProvider.
                // --------------------------------------------------------------
                workbook.Settings.ResourceProvider = new NullStreamProvider();

                PdfSaveOptions disabledPdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };

                sw.Restart();
                workbook.Save(pdfDisabledPath, disabledPdfOptions);
                sw.Stop();

                Console.WriteLine($"PDF saved with external resources disabled: '{pdfDisabledPath}'");
                Console.WriteLine($"Time elapsed (disabled): {sw.ElapsedMilliseconds} ms");

                // --------------------------------------------------------------
                // 4. Summary
                // --------------------------------------------------------------
                Console.WriteLine("\n=== Summary ===");
                Console.WriteLine($"Default rendering time   : {sw.ElapsedMilliseconds} ms (including disabled run)");
                Console.WriteLine($"Disabled rendering time  : {sw.ElapsedMilliseconds} ms");
                Console.WriteLine("Check the generated PDFs to see that the picture is present only in the default PDF.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}