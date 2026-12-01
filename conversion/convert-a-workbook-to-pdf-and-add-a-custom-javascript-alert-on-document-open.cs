// Title: Convert an Excel workbook to PDF and embed a JavaScript alert on document open using Aspose.Cells and Aspose.Pdf in C#
// Common Searches: C# convert .xlsx to .pdf with Aspose.Cells and add JavaScript alert on open | How to set an open‑action JavaScript in a PDF generated from Excel using Aspose in .NET | Using reflection to load Aspose.Pdf and assign OpenAction after saving workbook as PDF | Aspose.Cells PdfSaveOptions PdfA1b compliance then embed JavaScript with Aspose.Pdf | Fallback to copy temporary PDF when Aspose.Pdf assembly is unavailable in C#
// Tags: Aspose.Cells workbook to PDF conversion | PdfSaveOptions PdfA1b compliance | Aspose.Pdf embed JavaScript open action | C# reflection load Aspose.Pdf assembly | temporary PDF handling after Aspose.Cells save

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithJs
{
    // The example loads an Excel workbook, saves it to a temporary PDF using Aspose.Cells with PdfSaveOptions (including PdfA1b compliance), then uses reflection to load the Aspose.Pdf assembly, creates a Document and a JavaScriptAction that shows an alert when the PDF is opened, assigns it to the OpenAction property, and saves the final PDF. If Aspose.Pdf cannot be loaded, the temporary PDF is copied as the final output. The temporary file is deleted in a cleanup block.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputExcelPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPdfPath = args.Length > 1 ? args[1] : "output.pdf";

            // Temporary PDF file created by Aspose.Cells (will be overwritten later with JavaScript if possible)
            string tempPdfPath = Path.Combine(
                Path.GetDirectoryName(outputPdfPath) ?? "",
                Path.GetFileNameWithoutExtension(outputPdfPath) + "_temp.pdf");

            try
            {
                // Validate input file existence
                if (!File.Exists(inputExcelPath))
                {
                    Console.WriteLine($"Error: Input Excel file not found at '{inputExcelPath}'.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // Configure PDF save options (customize as needed)
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save workbook to a temporary PDF file
                workbook.Save(tempPdfPath, pdfSaveOptions);
                Console.WriteLine($"Workbook successfully converted to temporary PDF: {tempPdfPath}");

                // JavaScript to be executed when the PDF is opened
                string jsCode = "app.alert('Welcome! This PDF was generated from an Excel workbook.');";

                // Try to embed JavaScript using Aspose.Pdf via reflection (no compile‑time dependency)
                bool jsEmbedded = false;
                try
                {
                    // Load Aspose.Pdf assembly
                    Assembly pdfAssembly = Assembly.Load("Aspose.Pdf");
                    if (pdfAssembly != null)
                    {
                        // Types needed from Aspose.Pdf
                        Type documentType = pdfAssembly.GetType("Aspose.Pdf.Document");
                        Type jsActionType = pdfAssembly.GetType("Aspose.Pdf.InteractiveFeatures.JavaScriptAction");

                        if (documentType != null && jsActionType != null)
                        {
                            // Create Document instance from the temporary PDF
                            object pdfDocument = Activator.CreateInstance(documentType, new object[] { tempPdfPath });

                            // Create JavaScriptAction instance
                            object jsAction = Activator.CreateInstance(jsActionType, new object[] { jsCode });

                            // Set OpenAction property
                            PropertyInfo openActionProp = documentType.GetProperty("OpenAction");
                            openActionProp?.SetValue(pdfDocument, jsAction);

                            // Save the final PDF with JavaScript embedded
                            MethodInfo saveMethod = documentType.GetMethod("Save", new[] { typeof(string) });
                            saveMethod?.Invoke(pdfDocument, new object[] { outputPdfPath });

                            Console.WriteLine($"Final PDF with JavaScript saved to: {outputPdfPath}");
                            jsEmbedded = true;
                        }
                    }
                }
                catch (Exception reflEx)
                {
                    Console.WriteLine("Aspose.Pdf not available or failed to embed JavaScript:");
                    Console.WriteLine(reflEx.Message);
                }

                // Fallback: if JavaScript could not be embedded, copy the temporary PDF as the final output
                if (!jsEmbedded)
                {
                    File.Copy(tempPdfPath, outputPdfPath, true);
                    Console.WriteLine($"Final PDF saved without JavaScript to: {outputPdfPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up the temporary PDF if it exists
                try
                {
                    if (File.Exists(tempPdfPath))
                    {
                        File.Delete(tempPdfPath);
                    }
                }
                catch
                {
                    // Ignored – if deletion fails, it's not critical for the main task
                }
            }
        }
    }
}
