// Title: Embed a PowerPoint slide as a locked OLE object sized to cell G3 using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells embed PowerPoint slide as OLE object and lock it in Excel | How to set OLE object dimensions to match a specific Excel cell with Aspose.Cells | Add a pptx file as an OLE object in a worksheet and prevent resizing using Aspose.Cells | Retrieve pixel width and height of cell G3 for OLE placement in Aspose.Cells C# | Configure ProgID for embedded PowerPoint OLE object with Aspose.Cells API
// Tags: PowerPoint OLE embedding with Aspose.Cells | cell G3 dimension based OLE sizing | lock embedded OLE object in Excel | set ProgID for PowerPoint OLE in Aspose | add pptx as OleObject C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddOleObjectExample
{
    // The example loads or creates an Excel workbook, calculates the pixel width and height of cell G3, reads a PowerPoint file, embeds it as an OLE object positioned at G3 with matching dimensions, sets the ProgID to PowerPoint, locks the object and its aspect ratio, assigns a label, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to input files (adjust as needed)
            const string workbookPath = "InputWorkbook.xlsx";
            const string powerpointPath = "Slide.pptx"; // PowerPoint file containing the slide to embed
            const string outputPath = "OutputWorkbook.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create the workbook
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook because the input file was not found.");
                }

                // Use the first worksheet (you can change this as required)
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Determine the size of cell G3 (column G = index 6, row 3 = index 2)
                // -----------------------------------------------------------------
                const int targetRow = 2;      // zero‑based index for row 3
                const int targetColumn = 6;   // zero‑based index for column G

                // Ensure the row and column exist (Aspose.Cells creates them on demand)
                // Get width of column G in pixels
                double columnWidthPixels = sheet.Cells.GetColumnWidthPixel(targetColumn);
                // Get height of row 3 in pixels
                double rowHeightPixels = sheet.Cells.GetRowHeightPixel(targetRow);

                // Convert to integer values required by the OleObjects.Add method
                int oleWidth = (int)Math.Round(columnWidthPixels);
                int oleHeight = (int)Math.Round(rowHeightPixels);

                Console.WriteLine($"Cell G3 size: Width = {oleWidth} px, Height = {oleHeight} px.");

                // -----------------------------------------------------------------
                // 3. Load the PowerPoint file (the whole file is embedded; the slide
                //    will be displayed when the OLE object is opened)
                // -----------------------------------------------------------------
                if (!File.Exists(powerpointPath))
                {
                    throw new FileNotFoundException($"PowerPoint file not found: {powerpointPath}");
                }

                byte[] pptData = File.ReadAllBytes(powerpointPath);
                Console.WriteLine($"Read PowerPoint file \"{powerpointPath}\" ({pptData.Length} bytes).");

                // -----------------------------------------------------------------
                // 4. Add the OLE object to the worksheet
                // -----------------------------------------------------------------
                // The Add method signature:
                // int Add(int upperLeftRow, int upperLeftColumn, int height, int width, byte[] oleObjectData)
                int oleIndex = sheet.OleObjects.Add(targetRow, targetColumn, oleHeight, oleWidth, pptData);
                OleObject oleObject = sheet.OleObjects[oleIndex];

                Console.WriteLine($"OLE object added at row {targetRow + 1}, column {targetColumn + 1} (index {oleIndex}).");

                // -----------------------------------------------------------------
                // 5. Configure the OLE object
                // -----------------------------------------------------------------
                // Set the ProgID to PowerPoint. This tells Excel which application
                // should handle the embedded object.
                oleObject.ProgID = "PowerPoint.Show.12"; // For PowerPoint 2007‑2016 (pptx). Adjust if needed.

                // Lock the object so that users cannot move or resize it in the UI.
                // The Shape base class provides the IsLocked property.
                oleObject.IsLocked = true;

                // Optionally, keep the aspect ratio locked as well.
                oleObject.IsLockAspectRatio = true;

                // Provide a friendly label (displayed when the object is selected)
                oleObject.Label = "Embedded PowerPoint Slide";

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full details
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.GetType().FullName);
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
