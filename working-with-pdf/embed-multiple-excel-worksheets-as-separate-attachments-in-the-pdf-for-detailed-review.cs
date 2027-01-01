using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace EmbedWorksheetsAsPdfAttachments
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Adjust these paths as needed. The input Excel file must exist.
            // -----------------------------------------------------------------
            string excelPath = "input.xlsx";
            string outputPdfPath = "Workbook_With_Sheet_Attachments.pdf";

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(excelPath);
                int sheetCount = workbook.Worksheets.Count;

                // -------------------------------------------------------------
                // 1) Create a simple cover PDF (main document) that will hold
                //    the attachments.
                // -------------------------------------------------------------
                Workbook coverWb = new Workbook();
                Worksheet coverSheet = coverWb.Worksheets[0];
                coverSheet.Name = "Cover";
                coverSheet.Cells["A1"].PutValue($"Workbook: {Path.GetFileName(excelPath)}");
                coverSheet.Cells["A2"].PutValue($"Generated on: {DateTime.Now}");
                coverSheet.Cells["A4"].PutValue("The following worksheets are attached as separate PDF files.");

                // Save the cover page to a memory stream.
                using (MemoryStream coverPdfStream = new MemoryStream())
                {
                    PdfSaveOptions coverOptions = new PdfSaveOptions
                    {
                        // Only the cover sheet is needed.
                        SheetSet = new SheetSet(new int[] { 0 })
                    };
                    coverWb.Save(coverPdfStream, coverOptions);
                    coverPdfStream.Position = 0; // Reset for reading.

                    // ---------------------------------------------------------
                    // 2) Load Aspose.Pdf assembly via reflection (no compile‑time reference).
                    // ---------------------------------------------------------
                    Assembly pdfAssembly = null;
                    try
                    {
                        pdfAssembly = Assembly.Load("Aspose.Pdf");
                    }
                    catch
                    {
                        // Fallback: try loading from the executable directory.
                        string asmPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Aspose.Pdf.dll");
                        if (File.Exists(asmPath))
                            pdfAssembly = Assembly.LoadFrom(asmPath);
                    }

                    if (pdfAssembly == null)
                    {
                        Console.WriteLine("Error: Aspose.Pdf assembly not found. Attachments cannot be added.");
                        return;
                    }

                    // Create the main PDF document from the cover stream.
                    Type docType = pdfAssembly.GetType("Aspose.Pdf.Document");
                    if (docType == null)
                    {
                        Console.WriteLine("Error: Unable to locate Aspose.Pdf.Document type.");
                        return;
                    }

                    object finalPdf = Activator.CreateInstance(docType, coverPdfStream);
                    PropertyInfo attachmentsProp = docType.GetProperty("Attachments");
                    object attachments = attachmentsProp?.GetValue(finalPdf);
                    if (attachments == null)
                    {
                        Console.WriteLine("Error: Unable to access Attachments collection.");
                        return;
                    }

                    // ---------------------------------------------------------
                    // 3) Iterate through each worksheet, export it to a PDF
                    //    stream, and attach that stream to the final PDF.
                    // ---------------------------------------------------------
                    Type fileSpecType = pdfAssembly.GetType("Aspose.Pdf.FileSpecification");
                    MethodInfo addMethod = attachments.GetType().GetMethod("Add");

                    for (int i = 0; i < sheetCount; i++)
                    {
                        Worksheet ws = workbook.Worksheets[i];
                        string sheetName = ws.Name;

                        using (MemoryStream sheetPdfStream = new MemoryStream())
                        {
                            PdfSaveOptions sheetOptions = new PdfSaveOptions
                            {
                                // Export only the current sheet.
                                SheetSet = new SheetSet(new int[] { i })
                            };
                            workbook.Save(sheetPdfStream, sheetOptions);
                            sheetPdfStream.Position = 0; // Reset before attaching.

                            // Create a FileSpecification for the attachment via reflection.
                            object attachment = Activator.CreateInstance(fileSpecType, sheetPdfStream, $"{sheetName}.pdf");

                            // Add the attachment to the PDF.
                            addMethod.Invoke(attachments, new object[] { attachment });

                            Console.WriteLine($"Attached sheet '{sheetName}' as PDF.");
                        }
                    }

                    // ---------------------------------------------------------
                    // 4) Save the final PDF with all attachments.
                    // ---------------------------------------------------------
                    MethodInfo saveMethod = docType.GetMethod("Save", new[] { typeof(string) });
                    saveMethod.Invoke(finalPdf, new object[] { outputPdfPath });

                    Console.WriteLine($"PDF with embedded worksheet attachments saved to '{outputPdfPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}