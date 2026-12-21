// Title: Embedding a PDF as an OLE object with a custom icon in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells embed PDF file as OLE object with custom icon in Excel | How to add a PDF OLE object to a worksheet and show it as an icon using Aspose.Cells | Set DisplayAsIcon for an OLE object in Aspose.Cells C# example | Assign PDF byte array to OleObject.ObjectData in Aspose.Cells | Load workbook and insert PDF OLE object with label using Aspose.Cells for .NET | Aspose.Cells C# code to embed PDF and use PNG as OLE icon
// Tags: embed pdf oleobject aspocells c# | displayasicon property aspocells oleobject | custom png icon for pdf oleobject | assign objectdata bytearray worksheet aspocells | add oleobject to worksheet aspocells example | set oleobject label aspocells c#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectPdfDemo
{
    // Loads an existing workbook, reads a PDF and a PNG icon, adds the PDF as an OLE object to the first worksheet, configures it to display as an icon with a label, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these if necessary. The program will report any missing file.
            string workbookPath = "input.xlsx";
            string pdfPath = "sample.pdf";
            string iconPath = "icon.png";
            string outputPath = "output.xlsx";

            try
            {
                // Verify input files exist
                if (!File.Exists(workbookPath))
                    throw new FileNotFoundException($"Workbook file not found: {workbookPath}");
                if (!File.Exists(pdfPath))
                    throw new FileNotFoundException($"PDF file not found: {pdfPath}");
                if (!File.Exists(iconPath))
                    throw new FileNotFoundException($"Icon image file not found: {iconPath}");

                // Load the existing workbook
                Workbook workbook = new Workbook(workbookPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Read the PDF file (the data that will be embedded)
                byte[] pdfData = File.ReadAllBytes(pdfPath);

                // Read an image that will be used as the icon representation
                byte[] iconData = File.ReadAllBytes(iconPath);

                // Add an OLE object to the worksheet.
                // Parameters: upper left row, upper left column, height (pixels), width (pixels), icon image bytes
                int oleIndex = sheet.OleObjects.Add(2, 2, 100, 100, iconData);

                // Retrieve the newly added OleObject
                OleObject oleObject = sheet.OleObjects[oleIndex];

                // Assign the PDF data to the OLE object
                oleObject.ObjectData = pdfData;

                // Set the object to be displayed as an icon
                oleObject.DisplayAsIcon = true;

                // Optional: set a friendly label that appears under the icon
                oleObject.Label = "Embedded PDF Document";

                // Save the workbook with the embedded OLE object
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any error – do not hide failures
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
