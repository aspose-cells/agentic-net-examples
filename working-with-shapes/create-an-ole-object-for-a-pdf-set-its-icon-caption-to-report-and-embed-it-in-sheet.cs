// Title: Add a PDF OLE object with a custom icon and caption to an Excel worksheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# embed PDF as OLE object with custom icon label | how to set DisplayAsIcon and label for a PDF OLE object in Aspose.Cells | C# create OLE object from PDF and assign an icon caption in an Excel workbook | Aspose.Cells add PDF OLE object with AcroExch.Document.DC ProgID | embed PDF file as OLE object with custom icon in .xlsx using Aspose.Cells
// Tags: pdf ole embedding Aspose.Cells | custom icon for oleobject .net | displayasicon setting Aspose.Cells | pdf progid acroexch Aspose.Cells | worksheet oleobject addition c#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads a PDF and an icon image, creates a new workbook, adds an OLE object placeholder to the first worksheet, assigns the PDF bytes to the object, configures it to display as an icon with the caption "Report", sets the PDF ProgID, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Input files – adjust the paths as needed for your environment
            const string pdfPath = "sample.pdf";
            const string iconPath = "icon.png";
            const string outputPath = "WorkbookWithPdfOle.xlsx";

            // Verify that the required files exist
            if (!File.Exists(pdfPath))
                throw new FileNotFoundException($"PDF file not found: {pdfPath}");
            if (!File.Exists(iconPath))
                throw new FileNotFoundException($"Icon image file not found: {iconPath}");

            // Load the PDF and icon image into byte arrays
            byte[] pdfBytes = File.ReadAllBytes(pdfPath);
            byte[] iconBytes = File.ReadAllBytes(iconPath);

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add an OLE object placeholder. Parameters:
            // upper left row, upper left column, width (pixels), height (pixels), icon image data
            int oleIndex = worksheet.OleObjects.Add(2, 2, 100, 100, iconBytes);
            OleObject oleObject = worksheet.OleObjects[oleIndex];

            // Embed the PDF data
            oleObject.ObjectData = pdfBytes;

            // Configure the OLE object to be displayed as an icon with a custom caption
            oleObject.DisplayAsIcon = true;
            oleObject.ImageData = iconBytes;          // The icon image
            oleObject.Label = "Report";                // Icon caption
            oleObject.ProgID = "AcroExch.Document.DC"; // PDF ProgID (optional but recommended)

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
