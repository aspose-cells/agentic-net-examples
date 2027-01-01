using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectFromPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input PDF and optional icon image.
            // Adjust these paths to point to existing files on your machine.
            string pdfPath = "sample.pdf";
            string iconPath = "icon.png"; // Icon displayed for the OLE object. Can be any image.

            // Output Excel file.
            string outputPath = "WorkbookWithPdfOle.xlsx";

            try
            {
                // Validate input files.
                if (!File.Exists(pdfPath))
                {
                    Console.WriteLine($"Error: PDF file not found at '{pdfPath}'.");
                    return;
                }

                if (!File.Exists(iconPath))
                {
                    Console.WriteLine($"Error: Icon image file not found at '{iconPath}'.");
                    return;
                }

                // Read the PDF file into a byte array.
                byte[] pdfBytes = File.ReadAllBytes(pdfPath);

                // Read the icon image into a byte array (used as the visual representation of the OLE object).
                byte[] iconBytes = File.ReadAllBytes(iconPath);

                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the target cell (H4). Row and column indices are zero‑based.
                int targetRow = 3;      // Row 4 -> index 3
                int targetColumn = 7;   // Column H -> index 7

                // Desired size of the OLE object in pixels.
                int oleHeight = 200; // height in pixels
                int oleWidth = 150;  // width in pixels

                // Add the OLE object. The Add method creates a placeholder with the supplied image.
                int oleIndex = worksheet.OleObjects.Add(targetRow, targetColumn, oleHeight, oleWidth, iconBytes);

                // Retrieve the created OleObject instance.
                OleObject oleObject = worksheet.OleObjects[oleIndex];

                // Set the embedded PDF data.
                oleObject.ObjectData = pdfBytes;

                // Specify that the embedded data is a PDF file.
                oleObject.FileFormatType = FileFormatType.Pdf;

                // Optional: display the object as an icon with a custom label.
                oleObject.DisplayAsIcon = true;
                oleObject.Label = Path.GetFileName(pdfPath);
                // The ProgID for Adobe Acrobat PDF is typically "AcroExch.Document.11".
                // Setting it helps Excel know which application to use when opening the OLE object.
                oleObject.ProgID = "AcroExch.Document.11";

                // Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Embedded PDF OLE object placed at cell H4 with size {oleWidth}x{oleHeight} pixels.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}