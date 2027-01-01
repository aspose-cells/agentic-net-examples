using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the preview image and the file to embed.
            // Place these files in the executable folder or provide absolute paths.
            string imagePath = "preview.png";
            string embeddedFilePath = "embedded.docx";

            // Validate input files.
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

            try
            {
                // Load image bytes (visual representation of the OLE object).
                byte[] imageBytes = File.ReadAllBytes(imagePath);

                // Load the data that will be embedded inside the OLE object.
                byte[] embeddedBytes = File.ReadAllBytes(embeddedFilePath);

                // Create a new workbook.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "OLE Demo";

                // Define placement for the OLE object (zero‑based indices).
                int startRow = 5;      // Row 6 in Excel UI
                int startColumn = 2;   // Column C in Excel UI
                int width = 200;       // Width in pixels
                int height = 150;      // Height in pixels

                // Add the OLE object with the preview image.
                int oleIndex = sheet.OleObjects.Add(startRow, startColumn, width, height, imageBytes);
                OleObject ole = sheet.OleObjects[oleIndex];

                // Assign the embedded file data.
                ole.ObjectData = embeddedBytes;

                // Optional appearance settings.
                ole.DisplayAsIcon = true;
                ole.Label = Path.GetFileName(embeddedFilePath);
                ole.ProgID = "Word.Document.12";               // Adjust according to the embedded file type.
                ole.FileFormatType = FileFormatType.Docx;      // Adjust if needed.
                ole.IsLink = false;                            // Embedded, not linked.
                ole.AutoLoad = true;                           // Load automatically when workbook opens.

                // Freeze rows above the OLE object.
                // FreezePanes(row, column, freezedRows, freezedColumns)
                sheet.FreezePanes(ole.UpperLeftRow, 0, ole.UpperLeftRow, 0);

                // Save the workbook.
                string outputPath = "OleObjectWithFreeze.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'");
                Console.WriteLine($"OLE object placed at row {ole.UpperLeftRow + 1}, column {ole.UpperLeftColumn + 1}");
                Console.WriteLine($"Rows up to {ole.UpperLeftRow} are frozen.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}