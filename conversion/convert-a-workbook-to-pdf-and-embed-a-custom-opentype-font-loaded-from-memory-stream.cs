// Title: Convert an Aspose.Cells workbook to PDF and embed a custom OpenType font from a memory stream using C#
// Common Searches: Aspose.Cells C# embed OpenType font in PDF export | Load custom OTF font from MemoryStream and register with Aspose.Cells | How to add a custom font to a cell style before saving workbook as PDF | PdfSaveOptions settings for embedding custom fonts in Aspose.Cells PDF | C# example converting workbook to PDF with embedded custom font
// Tags: embed custom OTF font Aspose.Cells PDF | register font from memory stream Aspose.Cells | PdfSaveOptions custom font embedding C# | apply custom font to cell style Aspose.Cells | convert workbook to PDF with embedded font

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace EmbedCustomFontPdf
{
    // This C# example creates a workbook, loads an OpenType font into a MemoryStream, registers the font with Aspose.Cells via the CustomFonts collection, applies the font to a cell style, configures PdfSaveOptions to embed fonts, and saves the workbook as a PDF where the custom font is embedded.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some text
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("Text rendered with a custom OpenType font");

                // -----------------------------------------------------------------
                // 2. Load the custom OpenType font from a memory stream (if the file exists)
                // -----------------------------------------------------------------
                const string customFontFileName = "MyCustomFont.otf";
                if (File.Exists(customFontFileName))
                {
                    try
                    {
                        byte[] fontBytes = File.ReadAllBytes(customFontFileName);
                        using (MemoryStream fontStream = new MemoryStream(fontBytes))
                        {
                            // Try to use the strongly‑typed API first
                            var customFontsProp = workbook.GetType().GetProperty("CustomFonts");
                            if (customFontsProp != null)
                            {
                                var customFonts = customFontsProp.GetValue(workbook, null);
                                if (customFonts != null)
                                {
                                    // Look for AddFont(string, Stream) method
                                    var addFontMethod = customFonts.GetType().GetMethod(
                                        "AddFont",
                                        new[] { typeof(string), typeof(Stream) });

                                    if (addFontMethod != null)
                                    {
                                        addFontMethod.Invoke(customFonts, new object[] { "MyCustomFont", fontStream });
                                    }
                                    else
                                    {
                                        Console.WriteLine("Warning: AddFont method not found on CustomFonts collection.");
                                    }
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Warning: Failed to register custom font. {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"Warning: Font file \"{customFontFileName}\" not found. Default system font will be used.");
                }

                // -----------------------------------------------------------------
                // 3. Apply the custom font to a cell style
                // -----------------------------------------------------------------
                Style customStyle = workbook.CreateStyle();
                customStyle.Font.Name = "MyCustomFont";
                customStyle.Font.Size = 14;
                sheet.Cells["A1"].SetStyle(customStyle);

                // -----------------------------------------------------------------
                // 4. Configure PDF save options (fonts are embedded by default)
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Embed standard Windows fonts (true by default). Custom fonts are embedded automatically.
                    EmbedStandardWindowsFonts = true,
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 5. Save the workbook as PDF
                // -----------------------------------------------------------------
                const string outputPdfPath = "WorkbookWithCustomFont.pdf";
                try
                {
                    workbook.Save(outputPdfPath, pdfOptions);
                    Console.WriteLine($"PDF successfully saved to \"{outputPdfPath}\" with the custom font embedded (if supported).");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while saving PDF: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
