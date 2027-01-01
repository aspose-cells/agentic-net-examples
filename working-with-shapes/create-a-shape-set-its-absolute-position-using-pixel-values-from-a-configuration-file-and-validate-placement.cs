// Title: Add a rectangle shape to an Excel worksheet and position it using pixel offsets from a JSON config file with Aspose.Cells for .NET
// Common Searches: how to position an Aspose.Cells rectangle shape using pixel values from a JSON configuration in C# | read shape LeftToCorner and TopToCorner values from a JSON file and apply them in Aspose.Cells | validate that a shape's pixel coordinates match configuration after adding it to an Excel workbook with Aspose.Cells | generate default shapeConfig.json when missing for Aspose.Cells shape placement | set absolute pixel position of a shape in an Aspose.Cells workbook programmatically
// Tags: Aspose.Cells rectangle shape pixel placement | C# read shape coordinates from JSON file | apply LeftToCorner TopToCorner values in Excel workbook | shape placement verification in Aspose.Cells | auto-create default shapeConfig.json for Aspose.Cells

using System;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositioningDemo
{
    // Represents the configuration for shape placement.
    // The example reads pixel offsets (LeftToCorner, TopToCorner) from a JSON configuration file, creates a new workbook, adds a rectangle shape to the first worksheet, applies the absolute pixel positioning using the loaded values, verifies that the shape's properties match the configuration, and saves the workbook as an XLSX file.
    public class ShapeConfig
    {
        public int LeftToCorner { get; set; }
        public int TopToCorner { get; set; }
    }

    class Program
    {
        // Path to the JSON configuration file.
        private const string ConfigFilePath = "shapeConfig.json";

        // Path where the generated workbook will be saved.
        private const string OutputWorkbookPath = "ShapePositionDemo.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // Ensure a configuration file exists; create a default one if missing.
                if (!File.Exists(ConfigFilePath))
                {
                    var defaultConfig = new ShapeConfig { LeftToCorner = 50, TopToCorner = 50 };
                    string defaultJson = JsonSerializer.Serialize(defaultConfig, new JsonSerializerOptions { WriteIndented = true });
                    File.WriteAllText(ConfigFilePath, defaultJson);
                    Console.WriteLine($"Default configuration file created at '{ConfigFilePath}'.");
                }

                // 1. Load configuration.
                ShapeConfig config = LoadConfiguration(ConfigFilePath);
                Console.WriteLine($"Configuration loaded: LeftToCorner={config.LeftToCorner}, TopToCorner={config.TopToCorner}");

                // 2. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 3. Add a rectangle shape.
                // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                RectangleShape rectangle = worksheet.Shapes.AddRectangle(
                    topRow: 1,
                    top: 0,
                    leftColumn: 1,
                    left: 0,
                    height: 100,
                    width: 200);

                // 4. Apply absolute pixel positioning from the configuration.
                rectangle.LeftToCorner = config.LeftToCorner;
                rectangle.TopToCorner = config.TopToCorner;

                // 5. Validate that the shape's properties match the configuration.
                bool isLeftMatch = rectangle.LeftToCorner == config.LeftToCorner;
                bool isTopMatch = rectangle.TopToCorner == config.TopToCorner;

                if (isLeftMatch && isTopMatch)
                {
                    Console.WriteLine("Shape placement validated successfully.");
                }
                else
                {
                    Console.WriteLine("Shape placement validation failed.");
                    Console.WriteLine($"Expected LeftToCorner={config.LeftToCorner}, Actual={rectangle.LeftToCorner}");
                    Console.WriteLine($"Expected TopToCorner={config.TopToCorner}, Actual={rectangle.TopToCorner}");
                }

                // 6. Save the workbook to verify the shape appears at the expected location.
                workbook.Save(OutputWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{OutputWorkbookPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        /// <param name="path">Path to the JSON configuration file.</param>
        /// <returns>Deserialized ShapeConfig instance.</returns>
        private static ShapeConfig LoadConfiguration(string path)
        {
            if (!File.Exists(path))
            {
                throw new FileNotFoundException($"Configuration file not found at '{path}'.");
            }

            string jsonContent = File.ReadAllText(path);
            if (string.IsNullOrWhiteSpace(jsonContent))
            {
                throw new InvalidDataException("Configuration file is empty.");
            }

            ShapeConfig? config;
            try
            {
                config = JsonSerializer.Deserialize<ShapeConfig>(jsonContent, new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true
                });
            }
            catch (JsonException jsonEx)
            {
                throw new InvalidDataException("Failed to parse configuration JSON.", jsonEx);
            }

            if (config == null)
            {
                throw new InvalidDataException("Deserialized configuration is null.");
            }

            // Basic validation of pixel values (must be non‑negative).
            if (config.LeftToCorner < 0 || config.TopToCorner < 0)
            {
                throw new ArgumentOutOfRangeException("Pixel values must be zero or positive.");
            }

            return config;
        }
    }
}
