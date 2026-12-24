using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace NamedRangeImporter
{
    // Model that matches the JSON structure
    public class NamedRangeDefinition
    {
        public string Name { get; set; }
        public string SheetName { get; set; }
        public string Address { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Determine JSON input file path
            string jsonPath = args.Length > 0 ? args[0] : "namedRanges.json";

            if (!File.Exists(jsonPath))
            {
                Console.Error.WriteLine($"Error: JSON file not found at '{jsonPath}'.");
                return;
            }

            // Load and deserialize JSON
            List<NamedRangeDefinition> rangeDefs;
            try
            {
                string jsonContent = File.ReadAllText(jsonPath);
                rangeDefs = JsonSerializer.Deserialize<List<NamedRangeDefinition>>(jsonContent, new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true
                });
                if (rangeDefs == null)
                {
                    Console.Error.WriteLine("Error: JSON deserialization returned null.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error reading or parsing JSON: {ex.Message}");
                return;
            }

            // Create a new workbook (you can also load an existing template if needed)
            Workbook workbook = new Workbook();

            // Process each named range definition
            foreach (var def in rangeDefs)
            {
                if (string.IsNullOrWhiteSpace(def.Name) ||
                    string.IsNullOrWhiteSpace(def.SheetName) ||
                    string.IsNullOrWhiteSpace(def.Address))
                {
                    Console.Error.WriteLine("Warning: Skipping a definition with missing required fields.");
                    continue;
                }

                // Ensure the worksheet exists; create it if it does not
                Worksheet worksheet = GetOrCreateWorksheet(workbook, def.SheetName);

                // Build the RefersTo formula in A1 style, fully qualified with sheet name
                // Escape single quotes in sheet name if needed
                string safeSheetName = def.SheetName.Contains(" ")
                    ? $"'{def.SheetName.Replace("'", "''")}'"
                    : def.SheetName;
                string refersTo = $"={safeSheetName}!{def.Address}";

                try
                {
                    // Add the named range to the workbook's Names collection
                    int index = workbook.Worksheets.Names.Add(def.Name);
                    Name name = workbook.Worksheets.Names[index];
                    name.RefersTo = refersTo;

                    Console.WriteLine($"Created named range '{def.Name}' referring to {refersTo}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to create named range '{def.Name}': {ex.Message}");
                }
            }

            // Save the workbook
            string outputPath = "output.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Retrieves an existing worksheet by name or creates a new one if it does not exist.
        /// </summary>
        private static Worksheet GetOrCreateWorksheet(Workbook workbook, string sheetName)
        {
            // Search for the worksheet (case‑insensitive)
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (string.Equals(ws.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }
            }

            // Worksheet not found – create a new one
            int newIndex = workbook.Worksheets.Add();
            Worksheet newSheet = workbook.Worksheets[newIndex];
            newSheet.Name = sheetName;
            Console.WriteLine($"Created new worksheet '{sheetName}'.");
            return newSheet;
        }
    }
}