using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtTextReplacer
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: Excel file path and CSV mapping file path.
            // If not provided, use sample file names in the current directory.
            string excelPath = args.Length > 0 ? args[0] : "Input.xlsx";
            string csvPath   = args.Length > 1 ? args[1] : "Mapping.csv";

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV mapping file not found at '{csvPath}'.");
                return;
            }

            try
            {
                // Load mapping from CSV
                var textMap = LoadMapping(csvPath);
                Console.WriteLine($"Loaded {textMap.Count} mapping entries from CSV.");

                // Load workbook
                Workbook workbook = new Workbook(excelPath);
                Console.WriteLine($"Workbook '{excelPath}' loaded. Processing worksheets...");

                // Replace SmartArt text according to mapping
                int totalReplacements = ReplaceSmartArtText(workbook, textMap);

                // Save the modified workbook
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(excelPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(excelPath) + "_Modified.xlsx");

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. {totalReplacements} text items replaced.");
                Console.WriteLine($"Modified workbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Loads a CSV file where each line has: ShapeIdentifier,NewText
        /// Returns a dictionary mapping identifier -> new text.
        /// </summary>
        private static Dictionary<string, string> LoadMapping(string csvFilePath)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            using (var reader = new StreamReader(csvFilePath))
            {
                string line;
                int lineNumber = 0;
                while ((line = reader.ReadLine()) != null)
                {
                    lineNumber++;
                    // Skip empty lines
                    if (string.IsNullOrWhiteSpace(line))
                        continue;

                    // Split on first comma only to allow commas inside the new text (optional)
                    var parts = line.Split(new[] { ',' }, 2);
                    if (parts.Length != 2)
                    {
                        Console.WriteLine($"Warning: Invalid CSV format at line {lineNumber}. Expected 'Identifier,NewText'. Skipping.");
                        continue;
                    }

                    string key = parts[0].Trim();
                    string value = parts[1].Trim();

                    if (key.Length == 0)
                    {
                        Console.WriteLine($"Warning: Empty identifier at line {lineNumber}. Skipping.");
                        continue;
                    }

                    map[key] = value;
                }
            }
            return map;
        }

        /// <summary>
        /// Iterates through all worksheets and replaces text inside SmartArt shapes
        /// based on the provided mapping. Returns the total number of replacements made.
        /// </summary>
        private static int ReplaceSmartArtText(Workbook workbook, Dictionary<string, string> textMap)
        {
            int replacements = 0;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                ShapeCollection shapes = sheet.Shapes;

                // Collect shapes that are SmartArt first because GetResultOfSmartArt modifies the collection.
                var smartArtShapes = new List<SmartArtShape>();
                foreach (Shape shape in shapes)
                {
                    if (shape.IsSmartArt && shape is SmartArtShape smartArt)
                    {
                        smartArtShapes.Add(smartArt);
                    }
                }

                foreach (SmartArtShape smartArt in smartArtShapes)
                {
                    // Convert SmartArt to a GroupShape. This operation replaces the original SmartArt shape.
                    GroupShape group = smartArt.GetResultOfSmartArt();

                    if (group == null)
                    {
                        Console.WriteLine("Warning: GetResultOfSmartArt returned null for a SmartArt shape. Skipping.");
                        continue;
                    }

                    // Retrieve all shapes inside the group.
                    Shape[] groupedShapes = group.GetGroupedShapes();

                    foreach (Shape innerShape in groupedShapes)
                    {
                        // We are interested in TextBox shapes because they hold visible text.
                        if (innerShape is TextBox textBox)
                        {
                            // Use AlternativeText as the identifier (can be set manually in Excel).
                            string identifier = innerShape.AlternativeText?.Trim();

                            // If AlternativeText is empty, fall back to the current text content.
                            if (string.IsNullOrEmpty(identifier))
                                identifier = textBox.Text?.Trim();

                            if (identifier != null && textMap.TryGetValue(identifier, out string newText))
                            {
                                Console.WriteLine($"Replacing text for shape identifier '{identifier}' with '{newText}'.");
                                textBox.Text = newText;
                                replacements++;
                            }
                        }
                    }
                }
            }

            return replacements;
        }
    }
}