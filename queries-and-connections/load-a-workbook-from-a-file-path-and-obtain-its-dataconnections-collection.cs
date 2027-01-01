// Title: Load an Excel workbook from a file path and enumerate its DataConnections using Aspose.Cells for .NET
// Common Searches: c# aspose.cells load excel file from path and list data connections | how to get workbook.DataConnections collection from an existing .xlsx with Aspose.Cells | enumerate external connections in a loaded workbook using Aspose.Cells .NET API | retrieve and display all data connections of an Excel workbook in C#
// Tags: Aspose.Cells load workbook from file | Aspose.Cells enumerate DataConnections | Aspose.Cells external connection collection usage | C# read Excel data connections with Aspose.Cells | Workbook.DataConnections access in .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections; // Required for ExternalConnectionCollection

namespace AsposeCellsDataConnectionsDemo
{
    // The sample program accepts a workbook file path (via command line or user input), creates a minimal workbook if the file is missing, then loads the workbook with Aspose.Cells, accesses its DataConnections collection, and prints the total number of connections along with each connection's name, class type, source type, and command.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath;
            if (args.Length > 0)
            {
                workbookPath = args[0];
                Console.WriteLine($"Using workbook path from command line argument: {workbookPath}");
            }
            else
            {
                Console.Write("Enter the full path to the Excel workbook: ");
                workbookPath = Console.ReadLine()?.Trim() ?? string.Empty;
            }

            // Validate the path.
            if (string.IsNullOrWhiteSpace(workbookPath))
            {
                Console.WriteLine("Error: No workbook path provided.");
                return;
            }

            // If the file does not exist, create a minimal workbook for demonstration.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"File not found at '{workbookPath}'. Creating a sample workbook.");

                try
                {
                    // Create a new workbook with a single worksheet.
                    using (Workbook sampleWorkbook = new Workbook())
                    {
                        Worksheet sheet = sampleWorkbook.Worksheets[0];
                        sheet.Name = "SampleData";

                        // Populate some cells (optional, just to have content).
                        sheet.Cells["A1"].PutValue("ID");
                        sheet.Cells["B1"].PutValue("Name");
                        sheet.Cells["A2"].PutValue(1);
                        sheet.Cells["B2"].PutValue("Alice");
                        sheet.Cells["A3"].PutValue(2);
                        sheet.Cells["B3"].PutValue("Bob");

                        // Save the workbook to the requested location.
                        sampleWorkbook.Save(workbookPath);
                        Console.WriteLine($"Sample workbook saved to '{workbookPath}'.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            // Load the workbook and retrieve its DataConnections collection.
            try
            {
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    // Access the DataConnections property.
                    ExternalConnectionCollection dataConnections = workbook.DataConnections;

                    Console.WriteLine($"Workbook loaded successfully from '{workbookPath}'.");
                    Console.WriteLine($"Number of data connections: {dataConnections.Count}");

                    // List each connection's basic information if any exist.
                    for (int i = 0; i < dataConnections.Count; i++)
                    {
                        var connection = dataConnections[i];
                        Console.WriteLine($"Connection {i + 1}:");
                        Console.WriteLine($"  Name       : {connection.Name}");
                        Console.WriteLine($"  Class Type : {connection.ClassType}");
                        Console.WriteLine($"  Source Type: {connection.SourceType}");
                        Console.WriteLine($"  Command    : {connection.Command}");
                    }

                    // Optionally, you could manipulate the collection here (add, remove, etc.).
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook or accessing DataConnections: {ex.Message}");
            }
        }
    }
}
