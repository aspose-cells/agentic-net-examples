// Title: Rename a DBConnection's server and name in an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# replace old SQL server name in Excel DBConnection with Aspose.Cells | Aspose.Cells update external DBConnection connection string after database migration | How to rename DBConnection Name property in a .xlsx file using Aspose.Cells | Iterate workbook.DataConnections to change server name in C# | Save workbook with modified DBConnection strings using Aspose.Cells .NET
// Tags: modify DBConnection connectionstring Aspose.Cells | rename DBConnection server Aspose.Cells | update Excel external data connections C# | save workbook after connection update Aspose.Cells | iterate workbook.DataConnections Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace RenameDbConnectionDemo
{
    // The example loads a source Excel workbook, loops through its DataConnections collection, finds DBConnection objects, and replaces a specified old server substring with a new server value in both the ConnectionString and the connection's Name. If any connections are changed, the workbook is saved to a new file; otherwise, no output file is created.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Path to the source workbook (e.g., "source.xlsx")
            // 1 - Old server name (substring to replace in the connection string)
            // 2 - New server name (replacement value)
            // 3 - (Optional) Path to the destination workbook (e.g., "updated.xlsx")
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: RenameDbConnectionDemo <sourceWorkbook> <oldServer> <newServer> [destinationWorkbook]");
                return;
            }

            string sourcePath = args[0];
            string oldServer = args[1];
            string newServer = args[2];
            string destinationPath = args.Length >= 4 ? args[3] : Path.Combine(
                Path.GetDirectoryName(sourcePath) ?? Environment.CurrentDirectory,
                Path.GetFileNameWithoutExtension(sourcePath) + "_Renamed" + Path.GetExtension(sourcePath));

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source workbook not found at '{sourcePath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);
                ExternalConnectionCollection connections = workbook.DataConnections;

                bool anyUpdated = false;

                for (int i = 0; i < connections.Count; i++)
                {
                    ExternalConnection conn = connections[i];

                    // We are interested only in DBConnection objects
                    if (conn is DBConnection dbConn)
                    {
                        string originalConnectionString = dbConn.ConnectionString ?? string.Empty;

                        if (originalConnectionString.IndexOf(oldServer, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            string updatedConnectionString = originalConnectionString.Replace(oldServer, newServer, StringComparison.OrdinalIgnoreCase);
                            dbConn.ConnectionString = updatedConnectionString;

                            // Optionally rename the connection's Name property to reflect the new server
                            if (!string.IsNullOrEmpty(dbConn.Name))
                            {
                                dbConn.Name = dbConn.Name.Replace(oldServer, newServer, StringComparison.OrdinalIgnoreCase);
                            }

                            Console.WriteLine($"Updated DBConnection #{i + 1}:");
                            Console.WriteLine($"  Old ConnectionString: {originalConnectionString}");
                            Console.WriteLine($"  New ConnectionString: {updatedConnectionString}");
                            anyUpdated = true;
                        }
                        else
                        {
                            Console.WriteLine($"DBConnection #{i + 1} does not contain the old server name; no change applied.");
                        }
                    }
                    else
                    {
                        Console.WriteLine($"Connection #{i + 1} is not a DBConnection (type: {conn.GetType().Name}); skipped.");
                    }
                }

                if (anyUpdated)
                {
                    workbook.Save(destinationPath);
                    Console.WriteLine($"Workbook saved with updated connections to '{destinationPath}'.");
                }
                else
                {
                    Console.WriteLine("No DBConnection required updating. Workbook not saved.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
