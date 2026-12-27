using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectLabelDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "OleObjectWithLabel.xlsx");

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Prepare dummy data for the OLE object.
                //    In a real scenario you would load the actual binary data of the embedded file.
                //    Here we use a small byte array just to have a valid object.
                byte[] dummyOleData = new byte[] { 0x00, 0x01, 0x02, 0x03 };

                // 3. Add an OLE object to the worksheet.
                //    Parameters: upper left row, upper left column, height (pixels), width (pixels), object data.
                int oleIndex = worksheet.OleObjects.Add(5, 2, 150, 150, dummyOleData);
                OleObject oleObject = worksheet.OleObjects[oleIndex];

                // 4. Assign a custom display label to the OLE object.
                string customLabel = "My Custom OLE Label";
                oleObject.Label = customLabel;

                // 5. Save the workbook to disk.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");

                // 6. Reload the workbook to verify that the label was persisted.
                Workbook loadedWorkbook = new Workbook(outputPath);
                OleObject loadedOle = loadedWorkbook.Worksheets[0].OleObjects[0];
                Console.WriteLine($"Loaded OLE Object Label: \"{loadedOle.Label}\"");

                // Simple validation
                if (loadedOle.Label == customLabel)
                {
                    Console.WriteLine("Label verification succeeded.");
                }
                else
                {
                    Console.WriteLine("Label verification failed.");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}