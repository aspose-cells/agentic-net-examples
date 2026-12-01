// Title: Add the same WAV OLE object to every worksheet in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to embed the same WAV audio as an OLE object on all sheets with Aspose.Cells C# | batch insert OLE objects into each worksheet of an XLSX using Aspose.Cells .NET | set DisplayAsIcon and custom label for WAV OLE objects in Excel via Aspose.Cells | Aspose.Cells C# add OLE object with custom icon to multiple worksheets | programmatically embed audio file as OLE object across all worksheets
// Tags: aspocells embed wav ole object multiple worksheets | c# add oleobject with custom icon to excel sheets | set oleobject displayasicon and label aspocells | load wav and png bytes into oleobject aspocells | batch oleobject insertion aspocells .net

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddWavOleToAllSheets
{
    // The example loads an existing XLSX workbook, reads a WAV audio file and a PNG icon into byte arrays, then iterates over every worksheet. For each sheet it adds an OLE object at cell A1 using the icon as the visual representation, assigns the WAV bytes to ObjectData, enables DisplayAsIcon, sets a label based on the file name, and optionally defines a ProgID. After processing all worksheets the workbook is saved as a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string workbookPath = "input.xlsx";
            string outputPath   = "output.xlsx";
            string wavPath      = "sample.wav";
            string iconPath     = "icon.png";

            // Validate input files
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found – {workbookPath}");
                return;
            }
            if (!File.Exists(wavPath))
            {
                Console.WriteLine($"Error: WAV file not found – {wavPath}");
                return;
            }
            if (!File.Exists(iconPath))
            {
                Console.WriteLine($"Error: Icon image file not found – {iconPath}");
                return;
            }

            try
            {
                // Load the workbook (creates a new one if the file is empty)
                Workbook workbook = new Workbook(workbookPath);

                // Read the WAV file and the icon image into byte arrays
                byte[] wavBytes  = File.ReadAllBytes(wavPath);
                byte[] iconBytes = File.ReadAllBytes(iconPath);

                // Iterate through every worksheet and embed the same OLE object
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Add an OLE object using the icon image as the visual representation.
                    // Parameters: upperLeftRow, upperLeftColumn, height (pixels), width (pixels), image data (icon)
                    int oleIndex = sheet.OleObjects.Add(0, 0, 100, 100, iconBytes);

                    // Retrieve the newly added OleObject to set its data and properties
                    OleObject ole = sheet.OleObjects[oleIndex];

                    // Set the actual embedded object data (the WAV file)
                    ole.ObjectData = wavBytes;

                    // Optional: set the file format type if the enum supports WAV.
                    // If not available, leave it as default (Unknown) – the object will still be embedded.
                    // Uncomment the line below if FileFormatType.Wav exists in your Aspose.Cells version.
                    // ole.FileFormatType = FileFormatType.Wav;

                    // Display the OLE object as an icon with a label
                    ole.DisplayAsIcon = true;
                    ole.Label = Path.GetFileName(wavPath);

                    // You can also set a ProgID to hint the associated application (e.g., Windows Media Player)
                    // ole.ProgID = "WMP11.AssocFile.WAV";

                    Console.WriteLine($"Added WAV OLE object to worksheet \"{sheet.Name}\" at cell A1.");
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
