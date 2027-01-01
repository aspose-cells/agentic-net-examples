// Title: How to embed a WAV audio file as an OLE object in a specific Excel cell using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# embed wav audio as OLE object at cell C5 | Add audio icon OLE object to an Excel worksheet with Aspose.Cells .NET | Set a custom icon for an embedded WAV file using the Aspose.Cells API | Place an OLE object containing WAV data in a designated cell with Aspose.Cells | Save an Excel workbook that includes an embedded WAV file via Aspose.Cells C#
// Tags: aspose.cells embed audio oleobject | add oleobject with custom icon | set oleobject objectdata from wav | position oleobject at worksheet cell | displayasicon configuration for oleobject

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsertWavOleObject
{
    // The example creates a new workbook, reads a WAV file and an icon image, adds an OLE object anchored to a chosen cell (e.g., C5) with specified dimensions, assigns the WAV binary data to the object's ObjectData, configures it to display as an icon with a custom label, and saves the result as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input files – adjust these paths to point to existing files on your machine.
            string wavFilePath = "sample.wav";
            string iconFilePath = "audio_icon.png";
            string outputFilePath = "WorkbookWithWavOle.xlsx";

            // Validate input files.
            if (!File.Exists(wavFilePath))
            {
                Console.WriteLine($"Error: WAV file not found at '{wavFilePath}'.");
                return;
            }

            if (!File.Exists(iconFilePath))
            {
                Console.WriteLine($"Error: Icon image file not found at '{iconFilePath}'.");
                return;
            }

            try
            {
                // Read the binary data of the WAV file and the icon image.
                byte[] wavData = File.ReadAllBytes(wavFilePath);
                byte[] iconData = File.ReadAllBytes(iconFilePath);

                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the cell where the OLE object will be anchored.
                // For example, place it starting at cell C5 (row index 4, column index 2).
                int startRow = 4;      // Zero‑based index (C5 => row 4)
                int startColumn = 2;   // Zero‑based index (C5 => column 2)

                // Define the size of the OLE object in pixels.
                int width = 150;
                int height = 100;

                // Add the OLE object with the icon image as the visual representation.
                // The Add method returns the index of the newly created OleObject in the collection.
                int oleIndex = worksheet.OleObjects.Add(startRow, startColumn, height, width, iconData);

                // Retrieve the OleObject instance.
                OleObject oleObject = worksheet.OleObjects[oleIndex];

                // Set the embedded data to the WAV file.
                oleObject.ObjectData = wavData;

                // Optional: set additional properties.
                oleObject.DisplayAsIcon = true;                     // Show as an icon.
                oleObject.Label = Path.GetFileName(wavFilePath);    // Display label.
                oleObject.ProgID = "WavAudio";                     // ProgID for WAV files (generic).
                oleObject.FileFormatType = FileFormatType.Unknown; // No specific Excel file format.
                oleObject.ImageSourceFullName = iconFilePath;       // Path to the icon (used by Excel UI).

                // Save the workbook.
                workbook.Save(outputFilePath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputFilePath}'.");
                Console.WriteLine($"Embedded WAV OLE object placed at row {startRow + 1}, column {startColumn + 1}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
