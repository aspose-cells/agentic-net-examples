// Title: Listing PowerQuery formula names from external data connections in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# retrieve PowerQuery formula name from workbook external connection | C# enumerate external data connections and get PowerQuery formula details with Aspose.Cells | How to print PowerQuery formula definition from an Excel file using Aspose.Cells .NET | Extract PowerQuery metadata from an .xlsx workbook via Aspose.Cells API | List PowerQuery formula items for each connection in a workbook using C#
// Tags: enumerate external connections Aspose.Cells | extract PowerQuery formula details C# | list PowerQuery formula items Aspose.Cells | read PowerQuery metadata from .xlsx using .NET | display PowerQuery formula definition Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;
using Aspose.Cells.QueryTables;

namespace PowerQueryFormulaLister
{
    // The example loads an Excel workbook with Aspose.Cells, checks the file, iterates through its ExternalConnectionCollection, and for each connection prints the connection name, type, and associated PowerQueryFormula information—including name, definition, description, type, group name, and any PowerQueryFormulaItem names.
    class Program
    {
        static void Main(string[] args)
        {
            // Verify that a workbook path was supplied.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: PowerQueryFormulaLister <path-to-workbook.xlsx>");
                return;
            }

            string workbookPath = args[0];

            // Ensure the file exists before attempting to load it.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {workbookPath}");

                // Get the collection of external data connections.
                ExternalConnectionCollection connections = workbook.DataConnections;

                if (connections == null || connections.Count == 0)
                {
                    Console.WriteLine("No external data connections found in the workbook.");
                    return;
                }

                // Iterate through each connection and output PowerQuery formula information.
                foreach (ExternalConnection connection in connections)
                {
                    Console.WriteLine();
                    Console.WriteLine($"Connection Name: {connection.Name}");
                    Console.WriteLine($"Connection Type: {connection.GetType().Name}");

                    // The PowerQueryFormula property is available on all ExternalConnection types.
                    PowerQueryFormula powerQuery = connection.PowerQueryFormula;

                    if (powerQuery == null)
                    {
                        Console.WriteLine("  No PowerQuery formula associated with this connection.");
                        continue;
                    }

                    // Output the main formula details.
                    Console.WriteLine($"  PowerQuery Formula Name: {powerQuery.Name}");
                    Console.WriteLine($"  Formula Definition: {powerQuery.FormulaDefinition}");
                    Console.WriteLine($"  Description: {powerQuery.Description}");
                    Console.WriteLine($"  Type: {powerQuery.Type}");
                    Console.WriteLine($"  Group Name: {powerQuery.GroupName}");

                    // Output each item within the formula collection, if any.
                    if (powerQuery.PowerQueryFormulaItems != null && powerQuery.PowerQueryFormulaItems.Count > 0)
                    {
                        Console.WriteLine("  PowerQuery Formula Items:");
                        foreach (PowerQueryFormulaItem item in powerQuery.PowerQueryFormulaItems)
                        {
                            // Output available properties of the item.
                            Console.WriteLine($"    Item Name: {item.Name}");
                        }
                    }
                    else
                    {
                        Console.WriteLine("  No PowerQuery formula items found for this formula.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
