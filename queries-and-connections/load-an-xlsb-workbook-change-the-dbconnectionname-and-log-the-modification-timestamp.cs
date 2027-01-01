// Title: Rename DBConnection objects in an XLSB workbook, log the changes, and save with Level‑6 compression using Aspose.Cells for .NET (C#)
// Common Searches: how to change the name of a DBConnection in an XLSB file with Aspose.Cells C# | Aspose.Cells C# example for iterating workbook.DataConnections and renaming DBConnection | log timestamp when modifying external database connection name in Excel binary workbook using Aspose.Cells | save an XLSB workbook with specific compression level using XlsbSaveOptions in C# | C# code to verify external connections exist before renaming in Aspose.Cells
// Tags: rename DBConnection Aspose.Cells | XlsbSaveOptions compression Level6 | iterate workbook.DataConnections C# | log DBConnection name change timestamp | modify external data connections in XLSB

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDbConnectionModifier
{
    // The sample loads an XLSB workbook with Aspose.Cells, iterates through its DataConnections collection, identifies DBConnection objects, assigns each a new timestamped name, writes the old and new names to the console, and saves the workbook using XlsbSaveOptions with Level‑6 compression.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsb";
            const string outputPath = "output_modified.xlsb";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the XLSB workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the collection of external data connections
                ExternalConnectionCollection connections = workbook.DataConnections;

                if (connections == null || connections.Count == 0)
                {
                    Console.WriteLine("No external connections found in the workbook.");
                }
                else
                {
                    bool anyDbConnectionModified = false;

                    // Iterate through all connections and modify DBConnection names
                    for (int i = 0; i < connections.Count; i++)
                    {
                        ExternalConnection conn = connections[i];

                        // Process only DBConnection objects
                        if (conn is DBConnection dbConn)
                        {
                            string oldName = dbConn.Name; // Existing name
                            string newName = $"Modified_{DateTime.Now:yyyyMMdd_HHmmss}";

                            // Change the connection name
                            dbConn.Name = newName;

                            // Log the modification
                            Console.WriteLine($"[{DateTime.Now:O}] DBConnection name changed from '{oldName}' to '{newName}'.");
                            anyDbConnectionModified = true;
                        }
                    }

                    if (!anyDbConnectionModified)
                    {
                        Console.WriteLine("No DBConnection objects were found to modify.");
                    }
                }

                // Save the workbook with the changes using XlsbSaveOptions
                XlsbSaveOptions saveOptions = new XlsbSaveOptions
                {
                    // Default compression level is Level6; set explicitly for clarity
                    CompressionType = OoxmlCompressionType.Level6
                };

                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors without hiding them
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
