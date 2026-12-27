using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the logo image file (PNG, JPEG, BMP, etc.)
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

        // Create a new workbook (or load an existing one)
        Workbook workbook = new Workbook();

        // Access the first worksheet (index 0)
        Worksheet sheet = workbook.Worksheets[0];

        // Get the PageSetup object for the worksheet
        PageSetup pageSetup = sheet.PageSetup;

        // Insert the logo image into the right side of the header (index 2)
        // SetHeaderPicture takes the header/footer index (0=left,1=center,2=right) and the image bytes
        pageSetup.SetHeaderPicture(2, logoBytes);

        // Use the &G placeholder to display the picture in the right header
        pageSetup.SetHeader(2, "&G");

        // (Optional) Set left and center header text for demonstration
        pageSetup.SetHeader(0, "Company Confidential");
        pageSetup.SetHeader(1, "Sales Report");

        // Save the workbook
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