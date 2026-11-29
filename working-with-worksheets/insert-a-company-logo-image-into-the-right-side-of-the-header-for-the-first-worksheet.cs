// Title: Add a company logo to the right side of the header in the first worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# code to place a logo in the right header of an Excel sheet using Aspose.Cells | How to use PageSetup.SetHeaderPicture to add an image to the header in Aspose.Cells .NET | Insert a PNG logo into the right header of the first worksheet with Aspose.Cells | Embedding a company logo in Excel header via byte array in Aspose.Cells C# | Set header text and image together in an Aspose.Cells workbook
// Tags: set header picture right side Aspose.Cells C# | PageSetup.SetHeaderPicture with byte array | embed logo in Excel header Aspose.Cells | header placeholder &G usage Aspose.Cells | save workbook with header image .NET | first worksheet header customization Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace InsertHeaderLogo
{
    // The example checks for a logo file, reads it into a byte array, creates a Workbook, accesses the first Worksheet, and uses PageSetup.SetHeaderPicture(2, logoBytes) together with SetHeader(2, "&G") to embed the logo on the right side of the header. Optional left and center header text and a footer are added before saving the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the logo image file (PNG, JPEG, BMP, GIF, etc.)
            const string logoPath = "logo.png";

            // Verify that the logo file exists
            if (!File.Exists(logoPath))
            {
                Console.WriteLine($"Error: Logo image file \"{logoPath}\" not found.");
                return;
            }

            // Read the image bytes
            byte[] logoBytes;
            try
            {
                logoBytes = File.ReadAllBytes(logoPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading logo file: {ex.Message}");
                return;
            }

            // Create a new workbook (or load an existing one if needed)
            Workbook workbook = new Workbook();

            // Access the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Get the PageSetup object for the worksheet
            PageSetup pageSetup = worksheet.PageSetup;

            // Insert the logo image into the right side of the header (section index 2)
            // Section indices: 0 = left, 1 = center, 2 = right
            pageSetup.SetHeaderPicture(2, logoBytes);

            // Place the picture placeholder (&G) into the right header section
            pageSetup.SetHeader(2, "&G");

            // (Optional) Add text to the left and center header sections for context
            pageSetup.SetHeader(0, "Company Name");
            pageSetup.SetHeader(1, "Quarterly Report");

            // (Optional) Set a simple footer
            pageSetup.SetFooter(0, "Page &P of &N");

            // Save the workbook to a file
            const string outputPath = "WorkbookWithHeaderLogo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
