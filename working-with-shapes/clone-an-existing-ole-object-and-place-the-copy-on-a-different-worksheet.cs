// Title: Clone an OLE object from one worksheet to another with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy OLE object to a different worksheet | duplicate embedded Excel OLE object on another sheet using Aspose.Cells | programmatically clone OleObject properties in a .NET workbook | add the same OLE object to multiple worksheets with Aspose.Cells for .NET | how to recreate an OLE object on a new sheet in C# Aspose.Cells
// Tags: clone OLE object Aspose.Cells .NET | copy OleObject between worksheets C# | embed Excel file as OLE Aspose.Cells | recreate OLE object properties programmatically | add OLE object to new worksheet Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectCloneDemo
{
    // The example loads or creates a workbook, embeds an Excel file as an OLE object, adds a new worksheet, recreates the OLE object on that sheet by copying all relevant properties (image, data, ProgID, format, visual settings, etc.), and saves the workbook containing the cloned OLE object.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source workbook and the embedded file that will be used as OLE data.
            // Adjust these paths as needed; they must point to existing files.
            string sourceWorkbookPath = "SourceWorkbook.xlsx";
            string embeddedFilePath = "EmbeddedData.xls";
            string outputWorkbookPath = "ClonedOleObjectWorkbook.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Ensure the embedded file exists – this file will be the
                //    data of the OLE object we embed in the source workbook.
                // ------------------------------------------------------------
                if (!File.Exists(embeddedFilePath))
                {
                    throw new FileNotFoundException($"Embedded data file not found: {embeddedFilePath}");
                }

                // ------------------------------------------------------------
                // 2. Create a source workbook (or load an existing one) that
                //    contains at least one OLE object.
                // ------------------------------------------------------------
                Workbook sourceWorkbook;
                if (File.Exists(sourceWorkbookPath))
                {
                    sourceWorkbook = new Workbook(sourceWorkbookPath);
                    Console.WriteLine($"Loaded existing workbook: {sourceWorkbookPath}");
                }
                else
                {
                    // Create a new workbook and add an OLE object to it.
                    sourceWorkbook = new Workbook();
                    Worksheet srcSheet = sourceWorkbook.Worksheets[0];
                    srcSheet.Name = "SourceSheet";

                    // Use the embedded file as a placeholder preview image.
                    byte[] previewImage = File.ReadAllBytes(embeddedFilePath);

                    // Add the OLE object. The Add method expects height, width order.
                    int oleIndex = srcSheet.OleObjects.Add(2, 2, 150, 150, previewImage);
                    OleObject originalOle = srcSheet.OleObjects[oleIndex];

                    // Set the actual embedded data.
                    originalOle.ObjectData = File.ReadAllBytes(embeddedFilePath);
                    originalOle.ProgID = "Excel.Sheet.8";               // Excel 97-2003 workbook
                    originalOle.FileFormatType = FileFormatType.Excel97To2003;
                    originalOle.DisplayAsIcon = true;
                    originalOle.Label = "Embedded Excel Sample";
                    originalOle.IsLink = false;

                    // Save the source workbook for later reuse.
                    sourceWorkbook.Save(sourceWorkbookPath);
                    Console.WriteLine($"Created source workbook with an OLE object and saved as: {sourceWorkbookPath}");
                }

                // ------------------------------------------------------------
                // 3. Retrieve the first OLE object from the source worksheet.
                // ------------------------------------------------------------
                Worksheet sourceWorksheet = sourceWorkbook.Worksheets["SourceSheet"];
                if (sourceWorksheet == null)
                {
                    throw new InvalidOperationException("Source worksheet 'SourceSheet' not found.");
                }

                if (sourceWorksheet.OleObjects.Count == 0)
                {
                    throw new InvalidOperationException("No OLE objects found in the source worksheet.");
                }

                OleObject sourceOle = sourceWorksheet.OleObjects[0];
                Console.WriteLine($"Found OLE object in source worksheet. Label: {sourceOle.Label}");

                // ------------------------------------------------------------
                // 4. Add a new worksheet that will receive the cloned OLE object.
                // ------------------------------------------------------------
                Worksheet targetWorksheet = sourceWorkbook.Worksheets.Add("ClonedSheet");
                Console.WriteLine("Created target worksheet 'ClonedSheet'.");

                // ------------------------------------------------------------
                // 5. Clone the OLE object.
                //    Recreate it using the Add method and copy all relevant properties.
                // ------------------------------------------------------------
                byte[] previewData = sourceOle.ImageData;

                // Add a new OLE object to the target worksheet at a different location.
                // Note: Add(row, column, height, width, imageData)
                int clonedOleIndex = targetWorksheet.OleObjects.Add(
                    5,                     // Upper left row (zero‑based)
                    5,                     // Upper left column (zero‑based)
                    sourceOle.Height,      // Height
                    sourceOle.Width,       // Width
                    previewData);          // Preview image

                OleObject clonedOle = targetWorksheet.OleObjects[clonedOleIndex];

                // Copy the embedded binary data.
                clonedOle.ObjectData = sourceOle.ObjectData;

                // Copy other visual and functional properties.
                clonedOle.ProgID = sourceOle.ProgID;
                clonedOle.FileFormatType = sourceOle.FileFormatType;
                clonedOle.DisplayAsIcon = sourceOle.DisplayAsIcon;
                clonedOle.Label = sourceOle.Label + " (Copy)";
                clonedOle.IsLink = sourceOle.IsLink;
                clonedOle.AutoLoad = sourceOle.AutoLoad;
                clonedOle.AutoUpdate = sourceOle.AutoUpdate;
                clonedOle.IsAutoSize = sourceOle.IsAutoSize;
                clonedOle.ImageSourceFullName = sourceOle.ImageSourceFullName;
                clonedOle.ObjectSourceFullName = sourceOle.ObjectSourceFullName;
                clonedOle.ZOrderPosition = sourceOle.ZOrderPosition;
                clonedOle.AlternativeText = sourceOle.AlternativeText;
                clonedOle.Title = sourceOle.Title;
                clonedOle.IsHidden = sourceOle.IsHidden;
                clonedOle.IsAspectRatioLocked = sourceOle.IsAspectRatioLocked; // Updated property
                clonedOle.RotationAngle = sourceOle.RotationAngle;
                clonedOle.IsPrintable = sourceOle.IsPrintable;
                clonedOle.AutoShapeType = sourceOle.AutoShapeType;
                clonedOle.AnchorType = sourceOle.AnchorType;
                clonedOle.Placement = sourceOle.Placement;

                Console.WriteLine("Cloned OLE object added to 'ClonedSheet'.");

                // ------------------------------------------------------------
                // 6. Save the workbook with the cloned OLE object.
                // ------------------------------------------------------------
                sourceWorkbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved successfully as: {outputWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
