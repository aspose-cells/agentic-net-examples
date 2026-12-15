// Title: How to retrieve the name of the first external DBConnection in an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells get name of first external DBConnection in workbook | read external data connection name from Excel file with Aspose.Cells .NET | find first DBConnection object in workbook DataConnections collection using Aspose.Cells | Aspose.Cells retrieve external DBConnection Name property in C# example | list external database connections in Excel workbook using Aspose.Cells
// Tags: enumerate external DBConnection objects Aspose.Cells | access ExternalConnection Name property C# | Aspose.Cells workbook DataConnections API | extract external database connection details .NET | read Excel external connections with Aspose.Cells | C# iterate workbook DataConnections collection

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsExternalDbConnectionDemo
{
    // The example loads an Excel workbook with Aspose.Cells, accesses its DataConnections collection, iterates to locate the first DBConnection object, and prints the connection's Name property. It also includes file‑existence checks and exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                // Default path – adjust as needed.
                workbookPath = "input.xlsx";
            }

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    // Access the collection of external data connections.
                    ExternalConnectionCollection connections = workbook.DataConnections;

                    DBConnection firstDbConnection = null;

                    // Find the first DBConnection in the collection.
                    for (int i = 0; i < connections.Count; i++)
                    {
                        if (connections[i] is DBConnection dbConn)
                        {
                            firstDbConnection = dbConn;
                            break;
                        }
                    }

                    if (firstDbConnection != null)
                    {
                        // The Name property is defined in the base ExternalConnection class.
                        Console.WriteLine($"First DBConnection Name: {firstDbConnection.Name}");
                    }
                    else
                    {
                        Console.WriteLine("No DBConnection objects were found in the workbook.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}
