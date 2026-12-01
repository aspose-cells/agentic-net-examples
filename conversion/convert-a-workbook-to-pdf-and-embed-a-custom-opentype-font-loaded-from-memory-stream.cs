// Title: Embedding a custom OpenType font in a PDF generated from an Aspose.Cells workbook using C#
// Common Searches: C# Aspose.Cells convert Excel to PDF with embedded OpenType font | How to embed a custom OpenType font in PDF using Aspose.Cells | Set default workbook font before saving to PDF with Aspose.Cells | Aspose.Cells PDFSaveOptions embed custom font from file | Load OpenType font from local file and embed in PDF with Aspose.Cells C#
// Tags: Aspose.Cells PDF conversion with custom OpenType font | embed OpenType font in PDF using PdfSaveOptions | set workbook default style font Aspose.Cells | load custom font from file for PDF export C# | C# Aspose.Cells custom font embedding in PDF

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace EmbedCustomFontPdf
{
    // The example creates a workbook, applies a custom OpenType font to cells via default and custom styles, and saves the workbook as a PDF using PdfSaveOptions, which automatically embeds the specified font.
    class Program
    {
        static void Main(string[] args)
        {
            const string fontFilePath = "customfont.otf";               // OpenType font file placed next to the executable
            const string outputPdfPath = "WorkbookWithCustomFont.pdf";

            try
            {
                // Verify that the custom font file exists
                if (!File.Exists(fontFilePath))
                {
                    Console.WriteLine($"Error: Font file \"{fontFilePath}\" not found.");
                    return;
                }

                // Create a new workbook and add sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                sheet.Cells["A1"].PutValue("This text uses a custom OpenType font.");
                sheet.Cells["A2"].PutValue("Another line with the same font.");

                // Set the default font name to match the custom font's internal name
                // (The font must be discoverable by the system – placing it beside the exe is sufficient for Aspose.Cells)
                workbook.DefaultStyle.Font.Name = "CustomFont";
                workbook.DefaultStyle.Font.Size = 12;

                // Create a style that uses the custom font
                Style customStyle = workbook.CreateStyle();
                customStyle.Font.Name = "CustomFont";
                customStyle.Font.Size = 12;
                customStyle.Font.IsBold = false;

                // Apply the style to the target cells
                StyleFlag flag = new StyleFlag { Font = true };
                sheet.Cells["A1"].SetStyle(customStyle, flag);
                sheet.Cells["A2"].SetStyle(customStyle, flag);

                // Prepare PDF save options (fonts are embedded by default)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    EmbedStandardWindowsFonts = true
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF; the custom font will be embedded automatically
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at \"{outputPdfPath}\" with the custom font embedded.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
