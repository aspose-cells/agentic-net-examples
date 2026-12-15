// Title: Rename DBConnection names in all XLS workbooks in a folder using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells rename DBConnection name for each .xls file in a directory | How to batch update external data connection names in Excel 97-2003 files with Aspose.Cells | Load multiple .xls workbooks, change DBConnection.Name, and save in place using Aspose.Cells | Aspose.Cells C# iterate DataConnections collection and set new connection names
// Tags: batch rename DBConnection Aspose.Cells | process multiple XLS workbooks C# | update external data connections Aspose.Cells | save modified XLS workbook Aspose.Cells | iterate ExternalConnectionCollection C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace UpdateDbConnectionNames
{
    // The example scans a specified folder for *.xls files, loads each workbook with Aspose.Cells, iterates its DataConnections collection, renames any DBConnection objects using a filename‑based pattern, and saves the workbook back to the original file using XlsSaveOptions.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument: the full path to the directory that contains the *.xls files.
        /// If omitted, the program uses a folder named "InputXls" located beside the executable.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Determine the directory to process
                string targetDirectory = args.Length > 0
                    ? args[0]
                    : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "InputXls");

                if (!Directory.Exists(targetDirectory))
                {
                    Console.WriteLine($"Error: Directory does not exist -> {targetDirectory}");
                    return;
                }

                // Get all *.xls files (Excel 97‑2003 format) in the directory (non‑recursive)
                string[] xlsFiles = Directory.GetFiles(targetDirectory, "*.xls", SearchOption.TopDirectoryOnly);

                if (xlsFiles.Length == 0)
                {
                    Console.WriteLine($"No .xls files found in directory: {targetDirectory}");
                    return;
                }

                Console.WriteLine($"Found {xlsFiles.Length} .xls file(s) in \"{targetDirectory}\".");
                Console.WriteLine();

                // Process each workbook
                foreach (string filePath in xlsFiles)
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                    try
                    {
                        // Ensure the file exists before attempting to load
                        if (!File.Exists(filePath))
                        {
                            Console.WriteLine($"  File not found: {filePath}");
                            continue;
                        }

                        // Load the workbook preserving the original format
                        Workbook workbook = new Workbook(filePath);

                        // Access the collection of external data connections
                        ExternalConnectionCollection connections = workbook.DataConnections;

                        if (connections == null || connections.Count == 0)
                        {
                            Console.WriteLine("  No external connections found – skipping.");
                        }
                        else
                        {
                            // Iterate through all connections and update DBConnection names
                            for (int i = 0; i < connections.Count; i++)
                            {
                                ExternalConnection conn = connections[i];

                                // We are interested only in DBConnection objects
                                if (conn is DBConnection dbConn)
                                {
                                    // Example naming scheme: "<WorkbookFileName>_Conn<i>"
                                    string newName = $"{Path.GetFileNameWithoutExtension(filePath)}_Conn{i + 1}";
                                    Console.WriteLine($"  Updating DBConnection (original name: \"{dbConn.Name}\") to \"{newName}\"");
                                    dbConn.Name = newName;
                                }
                            }

                            // Save the workbook back to the same file using XlsSaveOptions
                            XlsSaveOptions saveOptions = new XlsSaveOptions(); // SaveFormat is read‑only and already set correctly
                            workbook.Save(filePath, saveOptions);
                            Console.WriteLine("  Save completed successfully.");
                        }
                    }
                    catch (Exception fileEx)
                    {
                        Console.WriteLine($"  Error processing \"{Path.GetFileName(filePath)}\": {fileEx.Message}");
                    }

                    Console.WriteLine();
                }

                Console.WriteLine("All files processed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }
    }
}
