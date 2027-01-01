using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddWavOleToAllSheets
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Usage: AddWavOleToAllSheets.exe <inputWorkbookPath> <wavFilePath> <outputWorkbookPath>
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: AddWavOleToAllSheets.exe <inputWorkbookPath> <wavFilePath> <outputWorkbookPath>");
                return;
            }

            string inputWorkbookPath = args[0];
            string wavFilePath = args[1];
            string outputWorkbookPath = args[2];

            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Input workbook not found: {inputWorkbookPath}");
                return;
            }

            if (!File.Exists(wavFilePath))
            {
                Console.WriteLine($"WAV file not found: {wavFilePath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Read the WAV file into a byte array (the embedded object data)
                byte[] wavData = File.ReadAllBytes(wavFilePath);

                // Optional: an icon image to represent the OLE object in the sheet.
                // For this example we use an empty byte array which results in the default Excel icon.
                byte[] iconImageData = new byte[0];

                // Iterate through all worksheets and add the same OLE object
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        // Add an OLE object placeholder at row 0, column 0 with size 100x100 pixels.
                        int oleIndex = sheet.OleObjects.Add(0, 0, 100, 100, iconImageData);

                        OleObject ole = sheet.OleObjects[oleIndex];

                        // Set the embedded object data (the WAV file)
                        ole.ObjectData = wavData;

                        // Configure display properties
                        ole.DisplayAsIcon = true;                     // Show as an icon
                        ole.Label = Path.GetFileName(wavFilePath);    // Tooltip / label
                        ole.ProgID = "WavFile";                       // Generic ProgID for WAV
                        ole.FileFormatType = FileFormatType.Unknown; // No specific Excel format

                        Console.WriteLine($"Added WAV OLE object to worksheet \"{sheet.Name}\" at index {oleIndex}.");
                    }
                    catch (Exception sheetEx)
                    {
                        Console.WriteLine($"Failed to add OLE object to worksheet \"{sheet.Name}\": {sheetEx.Message}");
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputWorkbookPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}