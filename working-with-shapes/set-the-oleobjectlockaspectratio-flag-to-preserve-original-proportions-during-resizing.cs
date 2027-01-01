using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Paths to the source files. Adjust these paths as needed.
            string imagePath = "OleObjectImage.jpg";          // Image that will be shown on the worksheet
            string embeddedFilePath = "EmbeddedData.xlsx";   // File that will be embedded as the OLE object
            string outputPath = "OleObjectWithLockAspectRatio.xlsx";

            // Verify that the required input files exist
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{Path.GetFullPath(imagePath)}'");
                return;
            }

            if (!File.Exists(embeddedFilePath))
            {
                Console.WriteLine($"Error: Embedded file not found at '{Path.GetFullPath(embeddedFilePath)}'");
                return;
            }

            // Load image bytes (used as the picture representation of the OLE object)
            byte[] imageData = File.ReadAllBytes(imagePath);

            // Load the data that will be embedded inside the OLE object
            byte[] objectData = File.ReadAllBytes(embeddedFilePath);

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add an OleObject to the worksheet.
            // Parameters: upper left row, upper left column, height (pixels), width (pixels), image data.
            int oleIndex = sheet.OleObjects.Add(5, 2, 200, 250, imageData);
            OleObject oleObject = sheet.OleObjects[oleIndex];

            // Assign the embedded file data to the OleObject
            oleObject.ObjectData = objectData;

            // Set the ProgID to indicate the type of the embedded object.
            // For an Excel workbook the ProgID is typically "Excel.Sheet".
            oleObject.ProgID = "Excel.Sheet";

            // IMPORTANT: Lock the aspect ratio so that resizing preserves the original proportions.
            oleObject.IsLockAspectRatio = true;

            // Demonstrate that the flag is set
            Console.WriteLine($"OleObject.IsLockAspectRatio = {oleObject.IsLockAspectRatio}");

            // Optional: attempt to change the height and observe that the width is automatically adjusted
            // (Aspose.Cells respects the flag when the object is rendered in Excel; here we just show the intent)
            oleObject.Height = 300; // Change height; width will be adjusted by Excel because of the lock

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}