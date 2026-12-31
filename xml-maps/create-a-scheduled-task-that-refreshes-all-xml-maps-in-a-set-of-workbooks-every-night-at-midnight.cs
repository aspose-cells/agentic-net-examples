using System;
using System.IO;
using System.Linq;
using System.Threading;
using Aspose.Cells;

namespace XmlMapRefreshScheduler
{
    class Program
    {
        // Interval of one day
        private static readonly TimeSpan DailyInterval = TimeSpan.FromDays(1);

        static void Main(string[] args)
        {
            // Expect the first argument to be the folder containing workbooks
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: XmlMapRefreshScheduler <workbooks_folder_path>");
                return;
            }

            string workbooksFolder = args[0];

            if (!Directory.Exists(workbooksFolder))
            {
                Console.WriteLine($"Error: Folder '{workbooksFolder}' does not exist.");
                return;
            }

            // Initial run immediately if it's already midnight, otherwise schedule for next midnight
            ScheduleNextRun(workbooksFolder);

            // Prevent the application from exiting
            Console.WriteLine("Press ENTER to stop the scheduler...");
            Console.ReadLine();
        }

        private static void ScheduleNextRun(string folderPath)
        {
            DateTime now = DateTime.Now;
            DateTime nextMidnight = now.Date.AddDays(1); // midnight of the next day
            TimeSpan timeToMidnight = nextMidnight - now;

            Console.WriteLine($"Current time: {now}. Next refresh scheduled at: {nextMidnight} (in {timeToMidnight}).");

            // Create a timer that triggers once at the next midnight
            Timer timer = null;
            timer = new Timer(state =>
            {
                try
                {
                    Console.WriteLine($"[{DateTime.Now}] Starting XML map refresh for folder: {folderPath}");
                    RefreshAllXmlMaps(folderPath);
                    Console.WriteLine($"[{DateTime.Now}] XML map refresh completed.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[{DateTime.Now}] Unexpected error during refresh: {ex.Message}");
                }
                finally
                {
                    // Reschedule for the next day
                    timer.Change(DailyInterval, Timeout.InfiniteTimeSpan);
                }
            }, null, timeToMidnight, Timeout.InfiniteTimeSpan);
        }

        private static void RefreshAllXmlMaps(string folderPath)
        {
            // Supported workbook extensions
            string[] extensions = new[] { ".xlsx", ".xlsm", ".xlsb", ".xls" };

            var workbookFiles = Directory.EnumerateFiles(folderPath, "*.*", SearchOption.AllDirectories)
                                         .Where(f => extensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase));

            foreach (string filePath in workbookFiles)
            {
                try
                {
                    Console.WriteLine($"Processing workbook: {filePath}");
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        if (workbook.Worksheets.XmlMaps.Count == 0)
                        {
                            Console.WriteLine("  No XML maps found. Skipping.");
                            continue;
                        }

                        foreach (XmlMap xmlMap in workbook.Worksheets.XmlMaps)
                        {
                            // Build an output XML file name based on workbook name and map name
                            string outputDirectory = Path.GetDirectoryName(filePath);
                            string workbookName = Path.GetFileNameWithoutExtension(filePath);
                            string safeMapName = MakeFileSystemSafe(xmlMap.Name);
                            string outputFile = Path.Combine(outputDirectory, $"{workbookName}_{safeMapName}.xml");

                            try
                            {
                                workbook.ExportXml(xmlMap.Name, outputFile);
                                Console.WriteLine($"  Exported XML map '{xmlMap.Name}' to '{outputFile}'.");
                            }
                            catch (Exception exportEx)
                            {
                                Console.WriteLine($"  Failed to export XML map '{xmlMap.Name}': {exportEx.Message}");
                            }
                        }

                        // If you need to persist any changes made to the workbook itself, uncomment the line below.
                        // workbook.Save(filePath);
                    }
                }
                catch (Exception wbEx)
                {
                    Console.WriteLine($"Failed to process workbook '{filePath}': {wbEx.Message}");
                }
            }
        }

        // Helper to replace characters that are invalid in file names
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}