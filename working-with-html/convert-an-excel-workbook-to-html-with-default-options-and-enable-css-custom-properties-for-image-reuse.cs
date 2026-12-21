// Title: Convert Excel workbook to HTML with embedded Base64 images and inline CSS using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to HTML with images embedded as Base64 | How to save a workbook as HTML with inline CSS using Aspose.Cells .NET | C# convert .xlsx to .html preserving pictures via Aspose.Cells HtmlSaveOptions | Enable image reuse through CSS custom properties when exporting Excel to HTML | Sample code for converting Excel to HTML with embedded images in .NET
// Tags: Aspose.Cells HtmlSaveOptions ExportImagesAsBase64 | Excel to HTML conversion C# Aspose.Cells | embed images as Base64 in HTML export Aspose.Cells | inline CSS for HTML workbook export Aspose.Cells | C# workbook Save as HTML with images

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example loads or creates an Excel workbook, optionally adds a picture, configures HtmlSaveOptions to embed images as Base64 and keep CSS inline, and then saves the workbook as an HTML file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel file and output HTML file.
            string inputPath = "sample.xlsx";
            string outputPath = "sample.html";

            Workbook workbook = null;

            // Load existing workbook if it exists; otherwise create a sample workbook.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                try
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Demo";

                    // Populate sample data.
                    sheet.Cells["A1"].PutValue("Aspose.Cells HTML Export Demo");
                    sheet.Cells["A2"].PutValue(DateTime.Now);
                    sheet.Cells["A4"].PutValue("Sample Data");
                    sheet.Cells["A5"].PutValue(10);
                    sheet.Cells["B5"].PutValue(20);
                    sheet.Cells["C5"].PutValue(30);
                    sheet.Cells["A6"].PutValue(40);
                    sheet.Cells["B6"].PutValue(50);
                    sheet.Cells["C6"].PutValue(60);

                    // Add a picture if the file exists.
                    string picturePath = "logo.png";
                    if (File.Exists(picturePath))
                    {
                        sheet.Pictures.Add(1, 3, picturePath);
                        Console.WriteLine($"Added picture \"{picturePath}\" to the workbook.");
                    }
                    else
                    {
                        Console.WriteLine($"Picture \"{picturePath}\" not found – proceeding without an image.");
                    }

                    // Save the sample workbook for reference.
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating sample workbook: {ex.Message}");
                    return;
                }
            }

            // Configure HTML save options.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Embed images directly as Base64 to enable CSS custom properties for image reuse.
                ExportImagesAsBase64 = true,
                // Keep CSS in the same file (default behavior).
                ExportWorksheetCSSSeparately = false
            };

            // Perform the conversion to HTML.
            try
            {
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully converted to HTML and saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during HTML conversion: {ex.Message}");
            }
        }
    }
}
