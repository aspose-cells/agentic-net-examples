// Title: How to embed a CSV file as an OLE object with a custom icon in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# embed CSV as OLE object with custom icon | Add OLE object to worksheet and set ProgID to Excel.CSV using Aspose.Cells | Create embedded OLE object from byte array in Aspose.Cells .NET | Display OLE object as icon and enable auto‑load in Excel workbook with Aspose.Cells | Save workbook with embedded CSV OLE object using Aspose.Cells C#
// Tags: OleObjects.Add with icon image | embed CSV data in OLE object | configure ProgID for CSV OLE | display OLE object as icon | auto load OLE object in workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectCsvDemo
{
    // The example loads a CSV file and an icon image, adds the CSV as an embedded OLE object to a worksheet using Aspose.Cells, sets the ProgID to "Excel.CSV", configures the object to display as an icon with auto‑load enabled, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these to point to real files on your machine.
            string csvFilePath = @"C:\Temp\sample.csv";
            string iconFilePath = @"C:\Temp\icon.png";
            string outputFilePath = @"C:\Temp\WorkbookWithCsvOle.xlsx";

            // Validate input files.
            if (!File.Exists(csvFilePath))
            {
                Console.WriteLine($"CSV file not found: {csvFilePath}");
                return;
            }

            if (!File.Exists(iconFilePath))
            {
                Console.WriteLine($"Icon image file not found: {iconFilePath}");
                return;
            }

            try
            {
                // Load (or create) a workbook.
                Workbook workbook = new Workbook(); // creates a new empty workbook
                Worksheet sheet = workbook.Worksheets[0];

                // Read the CSV data and the icon image into byte arrays.
                byte[] csvData = File.ReadAllBytes(csvFilePath);
                byte[] iconData = File.ReadAllBytes(iconFilePath);

                // Add an OLE object to the worksheet.
                // Parameters: upper left row, upper left column, width (pixels), height (pixels), image data for the icon.
                int oleIndex = sheet.OleObjects.Add(1, 1, 120, 120, iconData);
                OleObject oleObject = sheet.OleObjects[oleIndex];

                // Embed the CSV file data.
                oleObject.ObjectData = csvData;

                // Configure the OLE object to open with the appropriate application.
                // ProgID for CSV files in Excel is "Excel.CSV". You can also use "Excel.Sheet.8" for generic Excel files.
                oleObject.ProgID = "Excel.CSV";

                // Optional visual and behavior settings.
                oleObject.DisplayAsIcon = true;               // Show as an icon rather than the raw data.
                oleObject.Label = Path.GetFileName(csvFilePath); // Tooltip / label shown on the icon.
                oleObject.AutoLoad = true;                    // Load the object automatically when the workbook opens.
                oleObject.AutoUpdate = false;                 // Do not attempt to update the linked data automatically.
                oleObject.IsLink = false;                     // Ensure the object is embedded, not linked.

                // Save the workbook.
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputFilePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the OLE object:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
