using System;
using System.IO;
using Aspose.Cells;

namespace XmlMapBatchProcessor
{
    class Program
    {
        /// <summary>
        /// Batch adds an XML map (defined by an XSD file) to every workbook in a folder.
        /// Usage:
        ///   XmlMapBatchProcessor.exe <inputFolder> <xmlSchemaPath> [outputFolder]
        /// If outputFolder is omitted, the original files are overwritten.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: XmlMapBatchProcessor.exe <inputFolder> <xmlSchemaPath> [outputFolder]");
                return;
            }

            string inputFolder = args[0];
            string xmlSchemaPath = args[1];
            string outputFolder = args.Length >= 3 ? args[2] : null;

            // Verify input folder
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            // Verify XML schema file
            if (!File.Exists(xmlSchemaPath))
            {
                Console.WriteLine($"Error: XML schema file does not exist: {xmlSchemaPath}");
                return;
            }

            // Prepare output folder if supplied
            if (!string.IsNullOrEmpty(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating output folder '{outputFolder}': {ex.Message}");
                    return;
                }
            }

            // Determine a friendly name for the map (file name without extension)
            string mapName = Path.GetFileNameWithoutExtension(xmlSchemaPath);

            // Supported workbook extensions
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };

            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;
            int errorCount = 0;

            foreach (string filePath in workbookFiles)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                {
                    // Skip non-workbook files
                    continue;
                }

                Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");
                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Access the XmlMap collection at the workbook level
                    XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

                    // Check if a map with the same name already exists
                    bool mapExists = false;
                    foreach (XmlMap existingMap in xmlMaps)
                    {
                        if (string.Equals(existingMap.Name, mapName, StringComparison.OrdinalIgnoreCase))
                        {
                            mapExists = true;
                            Console.WriteLine($"  XML map '{mapName}' already exists in this workbook. Skipping addition.");
                            break;
                        }
                    }

                    if (!mapExists)
                    {
                        // Add the XML map from the XSD file
                        int mapIndex = xmlMaps.Add(xmlSchemaPath);
                        XmlMap addedMap = xmlMaps[mapIndex];
                        // Optionally set a custom name (overwrites default name derived from schema)
                        addedMap.Name = mapName;
                        Console.WriteLine($"  Added XML map '{mapName}' (Index: {mapIndex}).");
                    }

                    // Determine where to save the workbook
                    string savePath;
                    if (string.IsNullOrEmpty(outputFolder))
                    {
                        // Overwrite original file
                        savePath = filePath;
                    }
                    else
                    {
                        // Preserve directory structure relative to inputFolder
                        string relativePath = Path.GetRelativePath(inputFolder, filePath);
                        savePath = Path.Combine(outputFolder, relativePath);
                        string saveDir = Path.GetDirectoryName(savePath);
                        if (!Directory.Exists(saveDir))
                        {
                            Directory.CreateDirectory(saveDir);
                        }
                    }

                    // Save the workbook
                    workbook.Save(savePath);
                    Console.WriteLine($"  Saved workbook to: {savePath}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing file '{filePath}': {ex.Message}");
                    errorCount++;
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Batch processing completed. Successfully processed: {processedCount}, Errors: {errorCount}");
        }
    }
}