// Title: Insert the same picture as a footer watermark on every worksheet using Aspose.Cells for .NET
// Common Searches: c# aspose.cells add identical footer image to all worksheets | how to set a picture watermark in Excel footer with Aspose.Cells .NET | apply left footer picture to multiple sheets using Aspose.Cells API | aspose.cells SetFooterPicture example for batch worksheets | add png watermark to Excel footer across workbook in C#
// Tags: aspose.cells set left footer picture | batch apply footer watermark to worksheets | page setup footer picture c# | excel workbook footer image aspose | add png watermark to excel footer

using System;
using System.IO;
using Aspose.Cells;

namespace WatermarkFooterDemo
{
    // The code loads an Excel workbook and a PNG file, then iterates through each worksheet, using PageSetup.SetFooterPicture and SetFooter to place the same image as a left‑footer watermark, and finally saves the updated workbook as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";
            string imagePath    = args.Length > 1 ? args[1] : "watermark.png";
            string outputPath   = "output.xlsx";

            // Verify the image file exists
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at \"{imagePath}\".");
                return;
            }

            // Load image bytes once – the same image will be used for every worksheet
            byte[] imageBytes;
            try
            {
                imageBytes = File.ReadAllBytes(imagePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading image file: {ex.Message}");
                return;
            }

            // Load or create the workbook
            Workbook workbook;
            try
            {
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook \"{workbookPath}\" with {workbook.Worksheets.Count} worksheet(s).");
                }
                else
                {
                    workbook = new Workbook(); // creates a default single worksheet
                    Console.WriteLine($"Workbook file \"{workbookPath}\" not found. Created a new workbook with 1 worksheet.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Apply the picture watermark to the footer of every worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                try
                {
                    PageSetup pageSetup = sheet.PageSetup;

                    // Set the picture for the left footer (section 0). Use other sections (1=center, 2=right) if desired.
                    pageSetup.SetFooterPicture(0, imageBytes);

                    // Insert the picture placeholder &G into the same footer section
                    pageSetup.SetFooter(0, "&G");

                    Console.WriteLine($"Watermark applied to worksheet \"{sheet.Name}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to set watermark on worksheet \"{sheet.Name}\": {ex.Message}");
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
