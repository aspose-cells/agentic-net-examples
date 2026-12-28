using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsertVisioOleObject
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these to point to real files on your machine
            const string workbookPath = "VisioOleDemo.xlsx";
            const string visioFilePath = "SampleDiagram.vsdx";   // Visio diagram to embed
            const string previewImagePath = "VisioPreview.png"; // Small image that will be shown in the cell

            try
            {
                // Verify that the required files exist
                if (!File.Exists(visioFilePath))
                {
                    Console.WriteLine($"Visio file not found: {visioFilePath}");
                    return;
                }

                if (!File.Exists(previewImagePath))
                {
                    Console.WriteLine($"Preview image not found: {previewImagePath}");
                    return;
                }

                // Load the Visio file and the preview image into byte arrays
                byte[] visioData = File.ReadAllBytes(visioFilePath);
                byte[] previewImageData = File.ReadAllBytes(previewImagePath);

                // Create a new workbook (or load an existing one)
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "VisioSheet";

                // Choose the cell where the OLE object will be placed
                int targetRow = 5;      // zero‑based index (row 6 in Excel UI)
                int targetColumn = 2;   // zero‑based index (column C in Excel UI)

                // Determine the pixel size of the target cell
                int cellWidthPixels = sheet.Cells.GetColumnWidthPixel(targetColumn);
                int cellHeightPixels = sheet.Cells.GetRowHeightPixel(targetRow);

                // Add the OLE object using the preview image as the visual representation.
                // Overload: Add(int upperLeftRow, int upperLeftColumn, int height, int width, byte[] imageData)
                int oleIndex = sheet.OleObjects.Add(
                    targetRow,
                    targetColumn,
                    cellHeightPixels,
                    cellWidthPixels,
                    previewImageData);

                // Retrieve the newly added OleObject
                OleObject oleObject = sheet.OleObjects[oleIndex];

                // Set the actual Visio file data (embedded object)
                oleObject.ObjectData = visioData;

                // Set ProgID for Visio (helps Excel know which application should open the embedded file)
                oleObject.ProgID = "Visio.Drawing";

                // Display the preview image directly (not as an icon)
                oleObject.DisplayAsIcon = false;

                // Lock the OLE object so the user cannot move or resize it in the UI
                oleObject.IsLocked = true;

                // Anchor the object to the cell boundaries
                oleObject.AnchorType = ShapeAnchorType.TwoCellAnchor;

                // Save the workbook
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}