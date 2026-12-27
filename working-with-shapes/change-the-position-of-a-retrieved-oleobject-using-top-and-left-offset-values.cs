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
            // 1. Create a new workbook and obtain the first worksheet.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 2. Prepare image data for the OLE object's icon.
            //    Use a minimal 1x1 PNG encoded as Base64 to avoid System.Drawing dependency.
            // ------------------------------------------------------------
            const string pngBase64 =
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+X2ZcAAAAASUVORK5CYII=";
            byte[] imageData = Convert.FromBase64String(pngBase64);

            // ------------------------------------------------------------
            // 3. Prepare dummy object data to embed (a small text file content).
            // ------------------------------------------------------------
            byte[] objectData = System.Text.Encoding.UTF8.GetBytes("Sample embedded text content.");

            // ------------------------------------------------------------
            // 4. Add an OleObject to the worksheet.
            //    Parameters: upper left row, upper left column, width, height, image data.
            // ------------------------------------------------------------
            int oleIndex = sheet.OleObjects.Add(5, 2, 200, 150, imageData);
            OleObject ole = sheet.OleObjects[oleIndex];

            // Set the embedded object's binary data and a ProgID (example: Word document).
            ole.ObjectData = objectData;
            ole.ProgID = "Word.Document.12";
            ole.DisplayAsIcon = false; // show the image instead of an icon

            // ------------------------------------------------------------
            // 5. Display the original position.
            // ------------------------------------------------------------
            Console.WriteLine("=== Original Position ===");
            Console.WriteLine($"UpperLeftRow    = {ole.UpperLeftRow}");
            Console.WriteLine($"UpperLeftColumn = {ole.UpperLeftColumn}");
            Console.WriteLine($"Top (pixels)    = {ole.Top}");
            Console.WriteLine($"Left (pixels)   = {ole.Left}");

            // ------------------------------------------------------------
            // 6. Define offset values (in pixels) and apply them.
            // ------------------------------------------------------------
            int offsetTop = 30;   // move down 30 pixels
            int offsetLeft = 50;  // move right 50 pixels

            // Using pixel‑based properties (Top and Left are of type int in this API version).
            ole.Top += offsetTop;
            ole.Left += offsetLeft;

            // ------------------------------------------------------------
            // 7. Display the new position after applying offsets.
            // ------------------------------------------------------------
            Console.WriteLine("\n=== New Position ===");
            Console.WriteLine($"UpperLeftRow    = {ole.UpperLeftRow}");
            Console.WriteLine($"UpperLeftColumn = {ole.UpperLeftColumn}");
            Console.WriteLine($"Top (pixels)    = {ole.Top}");
            Console.WriteLine($"Left (pixels)   = {ole.Left}");

            // ------------------------------------------------------------
            // 8. Save the workbook to verify the change.
            // ------------------------------------------------------------
            string outputPath = Path.Combine(Environment.CurrentDirectory, "OleObjectPositionDemo.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            // Report full details of any failure.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}