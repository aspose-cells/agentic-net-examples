using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace EmojiPdfVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            // Output PDF file path
            string outputPdfPath = "emoji_output.pdf";

            // Unicode supplementary character (emoji) – 😀 (U+1F600)
            string emoji = char.ConvertFromUtf32(0x1F600);
            string cellText = $"Hello {emoji} World";

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook and put the emoji into a cell
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Cells["A1"].PutValue(cellText);

                // Use a font that is known to contain emoji glyphs
                Style style = worksheet.Cells["A1"].GetStyle();
                style.Font.Name = "Segoe UI Emoji"; // fallback to system default if not installed
                worksheet.Cells["A1"].SetStyle(style);

                // -------------------------------------------------
                // 2. Save the workbook as PDF
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure fonts are embedded so the emoji can be rendered
                    EmbedStandardWindowsFonts = true,
                    // Keep the original layout (one page per sheet is default)
                    OnePagePerSheet = false
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during PDF creation: {ex.Message}");
                return;
            }

            // -------------------------------------------------
            // 3. Verify that the emoji is present in the PDF bytes
            // -------------------------------------------------
            bool emojiFoundInPdf = false;
            try
            {
                if (File.Exists(outputPdfPath))
                {
                    byte[] pdfBytes = File.ReadAllBytes(outputPdfPath);
                    // Convert the raw bytes to a UTF‑8 string (PDF streams may be compressed,
                    // but the plain text representation often contains the Unicode characters.
                    // This simple check is sufficient for demonstration purposes.)
                    string pdfContent = Encoding.UTF8.GetString(pdfBytes);
                    if (pdfContent.Contains(emoji))
                    {
                        emojiFoundInPdf = true;
                    }
                }
                else
                {
                    Console.WriteLine($"PDF file not found at '{outputPdfPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading the generated PDF: {ex.Message}");
            }

            Console.WriteLine($"Emoji verification result: {(emojiFoundInPdf ? "SUCCESS – emoji detected" : "FAILURE – emoji not detected")}");
        }
    }
}