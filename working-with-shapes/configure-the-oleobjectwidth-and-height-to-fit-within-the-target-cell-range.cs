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
            // ------------------------------------------------------------
            // 1. Create the main workbook where the OleObject will be placed
            // ------------------------------------------------------------
            Workbook mainWorkbook = new Workbook();
            Worksheet mainSheet = mainWorkbook.Worksheets[0];

            // ------------------------------------------------------------
            // 2. Define the target cell range that should contain the OleObject
            //    Example range: B2:E6
            // ------------------------------------------------------------
            string targetRangeAddress = "B2:E6";
            // Fully qualify the Range type to avoid ambiguity with System.Range
            Aspose.Cells.Range targetRange = mainSheet.Cells.CreateRange(targetRangeAddress);

            // ------------------------------------------------------------
            // 3. Prepare the embedded object data.
            //    For demonstration we create a simple secondary workbook,
            //    write some data into it and obtain its binary representation.
            // ------------------------------------------------------------
            byte[] embeddedData;
            using (MemoryStream ms = new MemoryStream())
            {
                Workbook embeddedWorkbook = new Workbook();
                Worksheet embeddedSheet = embeddedWorkbook.Worksheets[0];
                embeddedSheet.Cells["A1"].PutValue("Embedded");
                embeddedSheet.Cells["A2"].PutValue("Workbook");
                embeddedWorkbook.Save(ms, SaveFormat.Xlsx);
                embeddedData = ms.ToArray();
            }

            // ------------------------------------------------------------
            // 4. Add the OleObject to the worksheet.
            //    Width and Height are set to 0 initially – they will be adjusted later.
            // ------------------------------------------------------------
            int oleIndex = mainSheet.OleObjects.Add(
                targetRange.FirstRow,          // Upper left row of the object
                targetRange.FirstColumn,       // Upper left column of the object
                0,                             // Initial width (points)
                0,                             // Initial height (points)
                embeddedData);                 // Binary data of the embedded file

            OleObject ole = mainSheet.OleObjects[oleIndex];

            // ------------------------------------------------------------
            // 5. Configure OleObject properties so that it fits exactly into the target range.
            // ------------------------------------------------------------
            ole.UpperLeftRow = targetRange.FirstRow;
            ole.UpperLeftColumn = targetRange.FirstColumn;

            // Fit the object to the range dimensions (Width/Height are in points)
            // OleObject.Width/Height are of type int, so cast from double.
            ole.Width = (int)Math.Round(targetRange.Width);
            ole.Height = (int)Math.Round(targetRange.Height);

            // Prevent automatic resizing based on content
            ole.IsAutoSize = false;

            // ------------------------------------------------------------
            // 6. Save the resulting workbook
            // ------------------------------------------------------------
            string outputPath = "OleObject_FitToRange.xlsx";
            mainWorkbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
            Console.WriteLine($"OleObject placed at {targetRangeAddress} with Width={ole.Width}pt, Height={ole.Height}pt.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}