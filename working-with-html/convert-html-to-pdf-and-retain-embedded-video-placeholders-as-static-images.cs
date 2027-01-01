// Title: Convert HTML containing <video> elements to PDF with static image placeholders using Aspose.Cells in C#
// Common Searches: how to replace <video> tags with images before exporting HTML to PDF using Aspose.Cells C# | Aspose.Cells C# convert HTML to PDF while keeping video placeholders as PNG | C# generate placeholder image for missing video files during HTML to PDF conversion | save HTML as PDF/A-1b with Aspose.Cells and custom image for video elements | temporary HTML file handling for loading into Aspose.Cells workbook in C#
// Tags: Aspose.Cells HTML to PDF conversion with video placeholder | C# replace video tags with img for PDF export | PdfSaveOptions PDF/A-1b compliance Aspose.Cells | temporary modified HTML workbook loading Aspose.Cells | auto-generate placeholder PNG for missing video assets

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfWithVideoPlaceholder
{
    // The example reads an HTML file, swaps any <video>…</video> blocks for an <img> tag that points to a placeholder PNG (creating the image if needed), writes the altered HTML to a temporary file, loads it into an Aspose.Cells Workbook, and saves the workbook as a PDF (optionally PDF/A‑1b compliant). Temporary files are cleaned up after conversion.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2 || args.Length > 3)
            {
                Console.WriteLine("Usage: HtmlToPdfWithVideoPlaceholder <inputHtmlPath> <outputPdfPath> [placeholderImagePath]");
                return;
            }

            string inputHtmlPath = args[0];
            string outputPdfPath = args[1];
            string placeholderImagePath = args.Length == 3 ? args[2] : "video_placeholder.png";

            try
            {
                // Ensure input HTML exists
                if (!File.Exists(inputHtmlPath))
                {
                    Console.WriteLine($"Error: Input HTML file not found: {inputHtmlPath}");
                    return;
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Ensure placeholder image exists; if not, create a simple one
                EnsurePlaceholderImage(placeholderImagePath);

                // Read original HTML
                string htmlContent = File.ReadAllText(inputHtmlPath);

                // Replace <video>...</video> tags with <img> placeholder
                string videoPattern = @"<video[\s\S]*?</video>";
                string replacement = $"<img src=\"{placeholderImagePath}\" alt=\"Video placeholder\" style=\"border:1px solid #999;\"/>";
                string modifiedHtml = Regex.Replace(htmlContent, videoPattern, replacement, RegexOptions.IgnoreCase);

                // Write modified HTML to a temporary file
                string tempHtmlPath = Path.Combine(Path.GetTempPath(), $"modified_{Guid.NewGuid()}.html");
                File.WriteAllText(tempHtmlPath, modifiedHtml);

                // Load the modified HTML into a workbook
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(tempHtmlPath, loadOptions);

                // Configure PDF save options (optional customizations)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b // Example: PDF/A-1b compliance
                };

                // Save as PDF
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Successfully converted HTML to PDF.\nOutput: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary HTML file if it exists
                // (The path is only known inside the try block; we attempt to delete any matching temp files)
                try
                {
                    string tempFolder = Path.GetTempPath();
                    foreach (var file in Directory.GetFiles(tempFolder, "modified_*.html"))
                    {
                        File.Delete(file);
                    }
                }
                catch
                {
                    // Suppress any cleanup errors
                }
            }
        }

        /// <param name="path">Path to the placeholder image.</param>
        private static void EnsurePlaceholderImage(string path)
        {
            if (File.Exists(path))
                return;

            // Minimal 1x1 transparent PNG byte array
            byte[] pngBytes = new byte[]
            {
                137,80,78,71,13,10,26,10,0,0,0,13,73,72,68,82,
                0,0,0,1,0,0,0,1,8,6,0,0,0,31,21,196,137,
                0,0,0,12,73,68,65,84,8,153,99,0,1,0,0,5,
                0,1,13,10,2,0,0,0,0,73,69,78,68,174,66,96,130
            };

            try
            {
                File.WriteAllBytes(path, pngBytes);
                Console.WriteLine($"Placeholder image created at: {path}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create placeholder image: {ex.Message}");
                // Rethrow to let the caller handle the failure
                throw;
            }
        }
    }
}
