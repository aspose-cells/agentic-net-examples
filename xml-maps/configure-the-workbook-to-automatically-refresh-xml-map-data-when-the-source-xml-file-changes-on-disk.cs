using System;
using System.IO;
using Aspose.Cells;

namespace XmlMapAutoRefreshDemo
{
    class Program
    {
        // Paths – adjust these to point to existing files on your machine
        private const string XmlFilePath = @"C:\Temp\SourceData.xml";
        private const string WorkbookPath = @"C:\Temp\XmlMappedWorkbook.xlsx";

        static void Main(string[] args)
        {
            // Ensure the XML source file exists
            if (!File.Exists(XmlFilePath))
            {
                Console.WriteLine($"XML source file not found: {XmlFilePath}");
                return;
            }

            // -----------------------------------------------------------------
            // 1. Create (or load) a workbook and associate an XmlMap with it
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Add a worksheet that will hold the imported XML data
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Add the XML map to the workbook (the Add method expects a path to an XSD or XML file)
            int mapIndex = workbook.Worksheets.XmlMaps.Add(XmlFilePath);
            XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];
            Console.WriteLine($"Added XmlMap: Name = {xmlMap.Name}, Root = {xmlMap.RootElementName}");

            // Initial import of the XML data into the worksheet (starting at cell A1)
            ImportXmlIntoWorkbook(workbook, XmlFilePath, sheet.Name, 0, 0);
            workbook.Save(WorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook created and saved to: {WorkbookPath}");

            // ---------------------------------------------------------------
            // 2. Set up a FileSystemWatcher to monitor changes to the XML file
            // ---------------------------------------------------------------
            FileSystemWatcher watcher = new FileSystemWatcher
            {
                Path = Path.GetDirectoryName(XmlFilePath),
                Filter = Path.GetFileName(XmlFilePath),
                NotifyFilter = NotifyFilters.LastWrite | NotifyFilters.Size | NotifyFilters.FileName
            };

            // Event handlers – we react to Changed, Created and Renamed events
            watcher.Changed += (s, e) => OnXmlFileChanged(e.FullPath);
            watcher.Created += (s, e) => OnXmlFileChanged(e.FullPath);
            watcher.Renamed += (s, e) => OnXmlFileChanged(e.FullPath);

            watcher.EnableRaisingEvents = true;
            Console.WriteLine("Monitoring XML file for changes. Press ENTER to exit.");

            // Keep the application alive until the user decides to quit
            Console.ReadLine();

            // Clean up
            watcher.Dispose();
            workbook.Dispose();
        }

        /// <summary>
        /// Handles the XML file change event – re‑imports the XML into the workbook
        /// and saves the workbook.
        /// </summary>
        /// <param name="xmlPath">Full path of the changed XML file.</param>
        private static void OnXmlFileChanged(string xmlPath)
        {
            // Small delay to allow the file write operation to complete
            System.Threading.Thread.Sleep(200);

            try
            {
                Console.WriteLine($"Detected change in XML file: {xmlPath}");

                // Load the existing workbook (or keep a reference if you prefer a static instance)
                Workbook wb = new Workbook(WorkbookPath);

                // Re‑import the XML data. The same sheet name and start cell are used as during initial import.
                ImportXmlIntoWorkbook(wb, xmlPath, "Data", 0, 0);

                // Optional: recalculate formulas if the XML data influences them
                wb.CalculateFormula();

                // Overwrite the existing workbook file
                wb.Save(WorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook refreshed and saved at {DateTime.Now:T}");
                wb.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while refreshing workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Imports XML data into a workbook at the specified location.
        /// </summary>
        private static void ImportXmlIntoWorkbook(Workbook wb, string xmlPath, string sheetName, int startRow, int startColumn)
        {
            // ImportXml updates existing data if the map already exists; otherwise it creates a new map.
            wb.ImportXml(xmlPath, sheetName, startRow, startColumn);
        }
    }
}