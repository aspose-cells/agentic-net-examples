using System;
using System.IO;
using System.Collections.Concurrent;
using System.Threading.Tasks;
using Aspose.Cells;

namespace XmlMapConcurrentImport
{
    class Program
    {
        // Adjust these paths as needed for your environment
        private const string WorkbooksInputFolder = "Workbooks";
        private const string WorkbooksOutputFolder = "ProcessedWorkbooks";
        private const string XmlDataFile = "Data.xml";          // XML data to import
        private const string XmlSchemaFile = "Schema.xsd";      // XML schema (XSD) for map creation
        private const string TargetSheetName = "Sheet1";        // Destination sheet name
        private const int StartRow = 0;                        // Zero‑based row index
        private const int StartColumn = 0;                     // Zero‑based column index

        static void Main(string[] args)
        {
            Console.WriteLine("=== Aspose.Cells XML Map Concurrent Import ===");

            // Validate input files and directories
            if (!Directory.Exists(WorkbooksInputFolder))
            {
                Console.WriteLine($"Error: Input folder \"{WorkbooksInputFolder}\" does not exist.");
                return;
            }

            if (!File.Exists(XmlDataFile))
            {
                Console.WriteLine($"Error: XML data file \"{XmlDataFile}\" not found.");
                return;
            }

            if (!File.Exists(XmlSchemaFile))
            {
                Console.WriteLine($"Error: XML schema file \"{XmlSchemaFile}\" not found.");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(WorkbooksOutputFolder);

            // Gather workbook files (support .xlsx and .xls)
            string[] workbookFiles = Directory.GetFiles(WorkbooksInputFolder, "*.*", SearchOption.TopDirectoryOnly);
            var supportedExtensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb" };
            var filesToProcess = new ConcurrentBag<string>();

            foreach (var file in workbookFiles)
            {
                if (Array.Exists(supportedExtensions, ext => ext.Equals(Path.GetExtension(file), StringComparison.OrdinalIgnoreCase)))
                {
                    filesToProcess.Add(file);
                }
            }

            if (filesToProcess.IsEmpty)
            {
                Console.WriteLine("No workbook files found to process.");
                return;
            }

            // Thread‑safe collections for reporting
            var successBag = new ConcurrentBag<string>();
            var failureBag = new ConcurrentBag<(string File, string Message)>();

            // Process each workbook concurrently
            ParallelOptions parallelOptions = new ParallelOptions
            {
                // Adjust MaxDegreeOfParallelism as needed; 0 = default (environment decides)
                MaxDegreeOfParallelism = Environment.ProcessorCount
            };

            Parallel.ForEach(filesToProcess, parallelOptions, workbookPath =>
            {
                try
                {
                    // Load workbook
                    Workbook workbook = new Workbook(workbookPath);

                    // Ensure the target sheet exists; create if missing
                    Worksheet targetSheet = null;
                    foreach (Worksheet ws in workbook.Worksheets)
                    {
                        if (ws.Name.Equals(TargetSheetName, StringComparison.OrdinalIgnoreCase))
                        {
                            targetSheet = ws;
                            break;
                        }
                    }

                    if (targetSheet == null)
                    {
                        targetSheet = workbook.Worksheets[workbook.Worksheets.Add()];
                        targetSheet.Name = TargetSheetName;
                    }

                    // Add XML map using the schema file
                    int mapIndex = workbook.Worksheets.XmlMaps.Add(XmlSchemaFile);
                    XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                    // Import XML data into the target sheet at the specified cell
                    workbook.ImportXml(XmlDataFile, targetSheet.Name, StartRow, StartColumn);

                    // Optional: Export the XML back to verify map (demonstration)
                    // string exportPath = Path.Combine(WorkbooksOutputFolder,
                    //     Path.GetFileNameWithoutExtension(workbookPath) + "_exported.xml");
                    // workbook.ExportXml(xmlMap.Name, exportPath);

                    // Save processed workbook
                    string outputFilePath = Path.Combine(WorkbooksOutputFolder,
                        Path.GetFileNameWithoutExtension(workbookPath) + "_processed.xlsx");
                    workbook.Save(outputFilePath, SaveFormat.Xlsx);

                    successBag.Add(outputFilePath);
                    Console.WriteLine($"[Success] Processed \"{Path.GetFileName(workbookPath)}\" -> \"{Path.GetFileName(outputFilePath)}\"");
                }
                catch (Exception ex)
                {
                    failureBag.Add((workbookPath, ex.Message));
                    Console.WriteLine($"[Error] Failed to process \"{Path.GetFileName(workbookPath)}\": {ex.Message}");
                }
            });

            // Summary
            Console.WriteLine();
            Console.WriteLine("=== Processing Summary ===");
            Console.WriteLine($"Total files discovered: {filesToProcess.Count}");
            Console.WriteLine($"Successfully processed: {successBag.Count}");
            Console.WriteLine($"Failed: {failureBag.Count}");

            if (failureBag.Count > 0)
            {
                Console.WriteLine();
                Console.WriteLine("Failed files details:");
                foreach (var failure in failureBag)
                {
                    Console.WriteLine($"- {Path.GetFileName(failure.File)} : {failure.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine("Processing complete. Press any key to exit.");
            Console.ReadKey();
        }
    }
}