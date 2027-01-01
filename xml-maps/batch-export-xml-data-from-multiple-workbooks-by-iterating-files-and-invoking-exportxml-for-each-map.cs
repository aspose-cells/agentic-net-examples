using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments:
        // 1. Path to the folder containing the source workbooks.
        // 2. Path to the folder where exported XML files will be saved.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <SourceWorkbookFolder> <OutputFolder>");
            return;
        }

        string sourceFolder = args[0];
        string outputFolder = args[1];

        if (!Directory.Exists(sourceFolder))
        {
            Console.WriteLine($"Error: Source folder does not exist: {sourceFolder}");
            return;
        }

        if (!Directory.Exists(outputFolder))
        {
            try
            {
                Directory.CreateDirectory(outputFolder);
                Console.WriteLine($"Created output folder: {outputFolder}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output folder: {ex.Message}");
                return;
            }
        }

        // Supported Excel extensions
        var supportedExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".xlsx", ".xls", ".xlsm", ".xlsb"
        };

        string[] allFiles = Directory.GetFiles(sourceFolder, "*.*", SearchOption.TopDirectoryOnly);
        int processedWorkbooks = 0;

        foreach (string workbookPath in allFiles)
        {
            if (!supportedExtensions.Contains(Path.GetExtension(workbookPath)))
                continue; // Skip non‑Excel files

            try
            {
                Console.WriteLine($"Processing workbook: {Path.GetFileName(workbookPath)}");
                Workbook wb = new Workbook(workbookPath);

                if (wb.Worksheets.XmlMaps.Count == 0)
                {
                    Console.WriteLine("  No XmlMap found in this workbook.");
                    continue;
                }

                for (int i = 0; i < wb.Worksheets.XmlMaps.Count; i++)
                {
                    XmlMap xmlMap = wb.Worksheets.XmlMaps[i];
                    string mapName = xmlMap.Name;

                    // Build a unique output file name: <WorkbookName>_<MapName>.xml
                    string outputFileName = $"{Path.GetFileNameWithoutExtension(workbookPath)}_{mapName}.xml";
                    string outputPath = Path.Combine(outputFolder, outputFileName);

                    // Export XML using the exact SDK signature:
                    // public void ExportXml(string mapName, string path)
                    wb.ExportXml(mapName, outputPath);
                    Console.WriteLine($"  Exported XmlMap '{mapName}' to '{outputFileName}'.");
                }

                processedWorkbooks++;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing '{workbookPath}': {ex.Message}");
            }
        }

        Console.WriteLine($"Batch export completed. Processed {processedWorkbooks} workbook(s).");
    }
}