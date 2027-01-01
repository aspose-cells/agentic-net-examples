// Title: Batch replace deprecated database name in DBConnection.Name for Excel workbooks using Aspose.Cells for .NET
// Common Searches: C# script to rename DBConnection.Name in multiple Excel files with Aspose.Cells | How to update external database connection names in a folder of .xlsx workbooks using Aspose.Cells | Automate replacement of old database name in Excel data connections across spreadsheets | Aspose.Cells bulk edit DBConnection.Name property for .xls, .xlsx, .ods files | Replace deprecated DB connection name in Excel workbooks programmatically .NET
// Tags: batch update DBConnection names Aspose.Cells | replace database name in Excel data connections .NET | iterate DataConnections collection C# | process multiple spreadsheet files Aspose.Cells | external DB connection rename Excel workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace ReplaceDeprecatedDbName
{
    // The utility scans a given directory for supported spreadsheet formats, loads each workbook with Aspose.Cells, iterates through its DataConnections collection, and replaces any occurrence of a specified old database name in DBConnection.Name with a new name. Modified workbooks are saved in place, and the tool reports the number of files processed and connections updated.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: ReplaceDeprecatedDbName <folderPath> <oldDbName> <newDbName>");
                return;
            }

            string folderPath = args[0];
            string oldDbName = args[1];
            string newDbName = args[2];

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: Folder \"{folderPath}\" does not exist.");
                return;
            }

            // Supported workbook extensions
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm", ".xls", ".ods", ".csv" };

            string[] files = Directory.GetFiles(folderPath, "*.*", SearchOption.AllDirectories);
            int processedCount = 0;
            int updatedCount = 0;

            foreach (string filePath in files)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // skip unsupported files

                try
                {
                    Console.WriteLine($"Processing workbook: {filePath}");
                    Workbook workbook = new Workbook(filePath);

                    bool workbookModified = false;

                    // Iterate over all external connections in the workbook
                    ExternalConnectionCollection connections = workbook.DataConnections;
                    for (int i = 0; i < connections.Count; i++)
                    {
                        ExternalConnection conn = connections[i];

                        // We are only interested in DBConnection objects
                        if (conn is DBConnection dbConn)
                        {
                            // DBConnection.Name is the property that holds the connection name.
                            // Some versions expose it via the 'Name' property inherited from ExternalConnection.
                            // If the property is not settable, this code will throw; we catch and report it.
                            string currentName = dbConn.Name ?? string.Empty;

                            if (currentName.Contains(oldDbName, StringComparison.OrdinalIgnoreCase))
                            {
                                string updatedName = currentName.Replace(oldDbName, newDbName, StringComparison.OrdinalIgnoreCase);
                                try
                                {
                                    dbConn.Name = updatedName; // set the new name
                                    Console.WriteLine($"  Updated DBConnection name from \"{currentName}\" to \"{updatedName}\"");
                                    workbookModified = true;
                                    updatedCount++;
                                }
                                catch (Exception setEx)
                                {
                                    Console.WriteLine($"  Warning: Unable to set DBConnection.Name for connection index {i}. {setEx.Message}");
                                }
                            }
                        }
                    }

                    if (workbookModified)
                    {
                        // Overwrite the original file (you may change this to save to a different folder)
                        workbook.Save(filePath);
                        Console.WriteLine($"  Workbook saved after modifications: {filePath}");
                    }
                    else
                    {
                        Console.WriteLine("  No matching DBConnection names found; workbook unchanged.");
                    }

                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file \"{filePath}\": {ex.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Processing complete. Workbooks examined: {processedCount}");
            Console.WriteLine($"DBConnection names updated: {updatedCount}");
        }
    }
}
