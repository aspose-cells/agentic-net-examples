// Title: How to save an Excel workbook with an embedded OLE object and preserve its properties using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add OLE object to worksheet and save workbook | Persist OLE object settings when exporting Excel with Aspose.Cells .NET | Save Excel file with embedded text file as OLE object using Aspose.Cells C# | Aspose.Cells set OLE object display as icon and keep properties on save | How to embed a Word document as OLE in an Excel workbook with Aspose.Cells
// Tags: add OLE object Aspose.Cells C# | save workbook with embedded OLE Aspose.Cells | set OLE object properties Aspose.Cells | embed text file as OLE Aspose.Cells | display OLE as icon Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectSample
{
    // The example creates a new workbook, inserts an OLE object (a text file) at cell C3, configures a comprehensive set of OleObject properties—including icon display, ProgID, file format, positioning, and visual attributes—and then saves the workbook as an .xlsx file, ensuring the embedded OLE object and all its settings are persisted.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare image data for the OLE object's icon/display.
                //    Using an empty byte array as placeholder (no System.Drawing dependency).
                // -----------------------------------------------------------------
                byte[] imageData = new byte[0];

                // -----------------------------------------------------------------
                // 2. Prepare embedded object data (a simple text file in this case).
                // -----------------------------------------------------------------
                string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeOleDemo");
                Directory.CreateDirectory(tempFolder);

                string textFilePath = Path.Combine(tempFolder, "SampleData.txt");
                File.WriteAllText(textFilePath, "This is sample text data embedded as an OLE object.");

                byte[] objectData = File.ReadAllBytes(textFilePath);

                // -----------------------------------------------------------------
                // 3. Create a new workbook and add the OLE object.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add OLE object with the image data (icon) at cell C3 (row 2, column 2)
                int oleIndex = sheet.OleObjects.Add(2, 2, 150, 150, imageData);
                OleObject ole = sheet.OleObjects[oleIndex];

                // -----------------------------------------------------------------
                // 4. Set OLE object properties to persist them.
                // -----------------------------------------------------------------
                ole.ObjectData = objectData;                     // Embedded file bytes
                ole.DisplayAsIcon = true;                        // Show as icon
                ole.ImageSourceFullName = "SampleIcon.png";      // Optional name
                ole.ProgID = "Word.Document.12";                 // Example ProgID (Word)
                ole.FileFormatType = FileFormatType.Docx;        // Corresponding format
                ole.ObjectSourceFullName = textFilePath;         // Path of source file
                ole.Label = "Embedded Text File";                // Tooltip/label
                ole.AutoUpdate = false;                          // No auto‑update
                ole.AutoLoad = true;                             // Load when workbook opens
                ole.MacroName = "";                              // No macro
                ole.ZOrderPosition = 1;                          // Frontmost
                ole.Name = "SampleOleObject";
                ole.AlternativeText = "Embedded text file as OLE";
                ole.Title = "Sample OLE Object";
                ole.IsHidden = false;
                ole.IsAspectRatioLocked = true;                  // Updated property
                ole.RotationAngle = 0;
                ole.IsPrintable = true;
                ole.AutoShapeType = AutoShapeType.Rectangle;
                ole.AnchorType = ShapeAnchorType.TwoCellAnchor;
                ole.Placement = PlacementType.MoveAndSize;
                ole.UpperLeftRow = 2;
                ole.UpperLeftColumn = 2;
                ole.LowerRightRow = 6;
                ole.LowerRightColumn = 6;

                // -----------------------------------------------------------------
                // 5. Save the workbook – the OLE object and all its properties are persisted.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "OleObjectDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine("The OLE object with its properties has been persisted.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the OLE object workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
