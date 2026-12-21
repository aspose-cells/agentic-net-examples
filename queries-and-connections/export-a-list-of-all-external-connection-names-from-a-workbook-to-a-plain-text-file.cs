// Title: Export all external connection names from an Excel workbook to a text file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export external connection names to txt | How to list data connections in an Excel file with Aspose.Cells .NET | Save workbook external connection names to a plain text file using C# | Retrieve external connection names from an .xlsx using Aspose.Cells | Command line tool to extract Excel data connection names with Aspose.Cells
// Tags: Aspose.Cells DataConnections API usage | C# write list of connections to text file | extract external connection names from Excel workbook | save connection names as plain text | enumerate workbook data connections in .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace ExportExternalConnectionNames
{
    // A console application that takes an input Excel workbook path and an output text file path, loads the workbook with Aspose.Cells, iterates the DataConnections collection to gather each connection's Name (handling nulls), and writes the names line‑by‑line to the specified text file while providing progress messages and error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ExportExternalConnectionNames.exe <inputWorkbookPath> <outputTextFilePath>");
                return;
            }

            string inputWorkbookPath = args[0];
            string outputTextFilePath = args[1];

            // Verify that the input workbook exists
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: The workbook file \"{inputWorkbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // The collection that holds external connections (data connections)
                ExternalConnectionCollection connections = workbook.DataConnections;

                // Prepare a list to hold connection names
                List<string> connectionNames = new List<string>();

                // Iterate through each external connection and collect its name
                foreach (ExternalConnection connection in connections)
                {
                    // Some connections may have a null or empty name; handle gracefully
                    string name = connection.Name ?? string.Empty;
                    connectionNames.Add(name);
                }

                // If there are no connections, inform the user but still create an empty file
                if (connectionNames.Count == 0)
                {
                    Console.WriteLine("No external connections were found in the workbook.");
                }
                else
                {
                    Console.WriteLine($"Found {connectionNames.Count} external connection(s).");
                }

                // Write the names to the output text file, one per line
                File.WriteAllLines(outputTextFilePath, connectionNames);
                Console.WriteLine($"External connection names have been exported to \"{outputTextFilePath}\".");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
