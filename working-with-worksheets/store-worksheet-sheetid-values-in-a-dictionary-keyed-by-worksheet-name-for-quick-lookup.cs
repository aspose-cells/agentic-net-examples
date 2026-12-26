using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace WorksheetSheetIdDictionaryDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line arguments.
        /// args[0] – path to the input Excel file (default: "input.xlsx").
        /// args[1] – worksheet name to look up (optional).
        /// </param>
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: Workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Build a dictionary: key = worksheet name, value = TabId (SheetId).
                Dictionary<string, int> sheetIdByName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Worksheet.Name is the visible name.
                    // Worksheet.TabId is the internal sheet identifier (SheetId).
                    sheetIdByName[sheet.Name] = sheet.TabId;
                }

                // Display all collected entries.
                Console.WriteLine("Worksheet Name -> SheetId (TabId) mapping:");
                foreach (KeyValuePair<string, int> kvp in sheetIdByName)
                {
                    Console.WriteLine($"  \"{kvp.Key}\" => {kvp.Value}");
                }

                // If a worksheet name was supplied, perform a lookup.
                if (args.Length > 1)
                {
                    string lookupName = args[1];
                    if (sheetIdByName.TryGetValue(lookupName, out int sheetId))
                    {
                        Console.WriteLine($"\nLookup: Worksheet \"{lookupName}\" has SheetId (TabId) = {sheetId}.");
                    }
                    else
                    {
                        Console.WriteLine($"\nLookup: Worksheet \"{lookupName}\" was not found in the workbook.");
                    }
                }
                else
                {
                    // Interactive lookup if no name provided via arguments.
                    Console.WriteLine("\nEnter a worksheet name to retrieve its SheetId (or press Enter to exit):");
                    while (true)
                    {
                        Console.Write("> ");
                        string input = Console.ReadLine();
                        if (string.IsNullOrWhiteSpace(input))
                            break;

                        if (sheetIdByName.TryGetValue(input, out int id))
                        {
                            Console.WriteLine($"Worksheet \"{input}\" has SheetId (TabId) = {id}.");
                        }
                        else
                        {
                            Console.WriteLine($"Worksheet \"{input}\" not found. Try another name or press Enter to quit.");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}