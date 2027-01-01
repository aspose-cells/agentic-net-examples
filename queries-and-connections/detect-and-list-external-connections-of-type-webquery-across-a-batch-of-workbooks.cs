// Title: List WebQuery external connections across multiple Excel workbooks with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells enumerate WebQuery connections in a folder of Excel files | how to extract web query URLs from multiple .xlsx workbooks using Aspose.Cells | batch process Excel workbooks to find external WebQuery data connections in .NET | list DataConnections of type WebQuery in Excel files with Aspose.Cells C# | detect and display WebQueryConnection properties across several workbooks
// Tags: enumerate WebQueryConnection in Excel workbooks | Aspose.Cells batch external data connections | retrieve web query URLs from .xlsx files | filter DataConnections by WebQuery type in C# | process multiple workbooks for external connections

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace DetectWebQueryConnections
{
    // The C# utility scans a given directory for Excel-compatible files, loads each workbook with Aspose.Cells, iterates its DataConnections collection, identifies WebQueryConnection objects, and prints detailed properties such as name, URL, HTML format, and refresh settings, while handling missing files and processing errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the folder to scan. If not provided, use the current directory.
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Console.Error.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                Environment.Exit(1);
            }

            // Supported Excel extensions
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb", ".ods", ".csv" };

            string[] files = Directory.GetFiles(folderPath, "*.*", SearchOption.TopDirectoryOnly);
            bool anyWorkbookFound = false;

            foreach (string filePath in files)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // Skip non‑Excel files

                anyWorkbookFound = true;
                Console.WriteLine($"Processing workbook: {Path.GetFileName(filePath)}");

                // Ensure the file actually exists before attempting to load it
                if (!File.Exists(filePath))
                {
                    Console.Error.WriteLine($"  File not found: {filePath}");
                    continue;
                }

                try
                {
                    // Load the workbook inside a using block to ensure resources are released.
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        ExternalConnectionCollection connections = workbook.DataConnections;

                        if (connections == null || connections.Count == 0)
                        {
                            Console.WriteLine("  No external connections found.");
                            continue;
                        }

                        bool anyWebQuery = false;

                        for (int i = 0; i < connections.Count; i++)
                        {
                            ExternalConnection conn = connections[i];

                            // Identify WebQuery connections by checking the concrete type.
                            if (conn is WebQueryConnection webConn)
                            {
                                anyWebQuery = true;
                                Console.WriteLine($"  Connection #{i + 1}:");
                                Console.WriteLine($"    Name               : {conn.Name}");
                                Console.WriteLine($"    ClassType          : {conn.ClassType}");
                                Console.WriteLine($"    URL                : {webConn.Url}");
                                Console.WriteLine($"    BackgroundRefresh  : {conn.BackgroundRefresh}");
                                Console.WriteLine($"    HtmlFormat         : {webConn.HtmlFormat}");
                                Console.WriteLine($"    IsHtmlTables       : {webConn.IsHtmlTables}");
                                Console.WriteLine($"    IsXml              : {webConn.IsXml}");
                                Console.WriteLine($"    IsTextDates        : {webConn.IsTextDates}");
                                Console.WriteLine($"    IsConsecutive      : {webConn.IsConsecutive}");
                            }
                        }

                        if (!anyWebQuery)
                        {
                            Console.WriteLine("  No WebQuery connections in this workbook.");
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"  Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }

                Console.WriteLine(); // Blank line for readability between workbooks
            }

            if (!anyWorkbookFound)
            {
                Console.WriteLine("No Excel workbooks were found in the specified folder.");
            }

            // Keep console window open when run from IDE (optional)
            if (Environment.UserInteractive)
            {
                Console.WriteLine("Press any key to exit...");
                Console.ReadKey();
            }
        }
    }
}
