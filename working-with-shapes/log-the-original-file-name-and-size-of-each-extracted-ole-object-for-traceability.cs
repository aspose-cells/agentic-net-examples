using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectExtractor
{
    class Program
    {
        /// <summary>
        /// Extracts all embedded OLE objects from an Excel workbook,
        /// logs the original file name (if available) and the size of each object,
        /// and saves the raw data to separate files for traceability.
        /// </summary>
        /// <param name="args">
        /// args[0] – Path to the source Excel file (required).
        /// args[1] – Path to the output directory where extracted OLE objects will be saved (optional, defaults to "ExtractedOleObjects" in the current folder).
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: OleObjectExtractor <input_excel_file> [output_directory]");
                    return;
                }

                string inputFilePath = args[0];
                if (!File.Exists(inputFilePath))
                {
                    Console.WriteLine($"Error: The file \"{inputFilePath}\" does not exist.");
                    return;
                }

                string outputDir = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "ExtractedOleObjects");
                Directory.CreateDirectory(outputDir);

                // Load the workbook
                Workbook workbook = new Workbook(inputFilePath);
                Console.WriteLine($"Workbook \"{Path.GetFileName(inputFilePath)}\" loaded successfully.");
                Console.WriteLine($"Processing {workbook.Worksheets.Count} worksheet(s)...");

                int totalOleObjects = 0;

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    OleObjectCollection oleObjects = sheet.OleObjects;
                    if (oleObjects == null || oleObjects.Count == 0)
                    {
                        continue; // No OLE objects on this sheet
                    }

                    Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {oleObjects.Count} OLE object(s).");

                    for (int i = 0; i < oleObjects.Count; i++)
                    {
                        OleObject ole = oleObjects[i];
                        totalOleObjects++;

                        // Retrieve the raw data of the embedded object
                        byte[] objectData = ole.ObjectData;
                        long dataSize = objectData?.LongLength ?? 0;

                        // Determine the original file name (if the workbook stored it)
                        string originalFileName = !string.IsNullOrEmpty(ole.ObjectSourceFullName)
                            ? Path.GetFileName(ole.ObjectSourceFullName)
                            : null;

                        // Fallback to the display label if it looks like a file name
                        if (string.IsNullOrEmpty(originalFileName) && !string.IsNullOrEmpty(ole.Label))
                        {
                            originalFileName = ole.Label;
                        }

                        // If still unknown, generate a unique name
                        if (string.IsNullOrEmpty(originalFileName))
                        {
                            originalFileName = $"OleObject_{totalOleObjects}_{Guid.NewGuid():N}.bin";
                        }

                        // Ensure the file name is safe for the file system
                        foreach (char invalidChar in Path.GetInvalidFileNameChars())
                        {
                            originalFileName = originalFileName.Replace(invalidChar, '_');
                        }

                        string outputFilePath = Path.Combine(outputDir, originalFileName);

                        // Write the data to disk (if any data is present)
                        if (objectData != null && objectData.Length > 0)
                        {
                            File.WriteAllBytes(outputFilePath, objectData);
                            Console.WriteLine($"[Extracted] Worksheet: \"{sheet.Name}\", OLE Index: {i}, Original File: \"{originalFileName}\", Size: {dataSize} bytes -> Saved to \"{outputFilePath}\"");
                        }
                        else
                        {
                            Console.WriteLine($"[Warning] Worksheet: \"{sheet.Name}\", OLE Index: {i}, Original File: \"{originalFileName}\" has no data (size = 0). No file written.");
                        }
                    }
                }

                Console.WriteLine($"Extraction complete. Total OLE objects processed: {totalOleObjects}");
                Console.WriteLine($"All extracted files are located in: {outputDir}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}