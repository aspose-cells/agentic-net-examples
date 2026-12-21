// Title: Create a rectangle shape in an Excel workbook, read its connection points, and verify them against a JSON configuration using Aspose.Cells for .NET
// Common Searches: how to get connection points of a shape in Aspose.Cells C# | validate Excel shape coordinates with a JSON file using Aspose.Cells | compare rectangle shape connection points to expected values in .NET | Aspose.Cells GetConnectionPoints example with tolerance comparison | generate JSON config from shape connection points in Aspose.Cells
// Tags: Aspose.Cells GetConnectionPoints C# | Excel shape coordinate validation JSON | rectangle shape connection points Aspose.Cells | floating point tolerance shape comparison .NET | save workbook after shape validation Aspose.Cells

using System;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Serialization;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsValidator
{
    // Model representing a single expected connection point
    // The sample creates a new workbook, adds a rectangle shape, extracts its connection points via GetConnectionPoints, loads expected points from a JSON configuration (or creates one from the actual points), compares each coordinate within a defined tolerance, reports mismatches, and saves the workbook for visual inspection.
    public class ExpectedPoint
    {
        [JsonPropertyName("X")]
        public float X { get; set; }

        [JsonPropertyName("Y")]
        public float Y { get; set; }
    }

    // Model representing the whole config file (array of points)
    public class Config
    {
        [JsonPropertyName("Points")]
        public ExpectedPoint[] Points { get; set; }
    }

    class Program
    {
        // Tolerance for floating‑point comparison
        private const float Tolerance = 0.001f;

        static int Main(string[] args)
        {
            try
            {
                // Paths (relative to executable directory)
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string configPath = Path.Combine(baseDir, "config.json");
                string outputPath = Path.Combine(baseDir, "output.xlsx");

                // Ensure output directory exists
                Directory.CreateDirectory(Path.GetDirectoryName(outputPath));

                // Create a new workbook and add a rectangle shape
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                // Using row 1, column 0 (zero‑based) and size 200x100 pixels
                Shape shape = worksheet.Shapes.AddRectangle(1, 0, 0, 0, 200, 100);

                // Retrieve actual connection points from the shape
                float[][] actualPoints = shape.GetConnectionPoints();

                // Load expected points from config file if it exists; otherwise use actual points as expected
                Config config;
                if (File.Exists(configPath))
                {
                    config = LoadConfig(configPath);
                }
                else
                {
                    // Create a config on‑the‑fly from the actual points
                    config = new Config
                    {
                        Points = actualPoints
                            .Select(p => new ExpectedPoint { X = p[0], Y = p[1] })
                            .ToArray()
                    };
                    Console.WriteLine($"Config file not found. Using shape's actual connection points as expected values.");
                }

                if (config?.Points == null || config.Points.Length == 0)
                {
                    Console.WriteLine("No expected points available for validation.");
                    return 1;
                }

                // Validate count
                if (actualPoints.Length != config.Points.Length)
                {
                    Console.WriteLine($"Mismatch in number of connection points. Expected: {config.Points.Length}, Actual: {actualPoints.Length}");
                    return 2;
                }

                // Compare each point
                bool allMatch = true;
                for (int i = 0; i < actualPoints.Length; i++)
                {
                    float actualX = actualPoints[i][0];
                    float actualY = actualPoints[i][1];
                    float expectedX = config.Points[i].X;
                    float expectedY = config.Points[i].Y;

                    bool xMatch = Math.Abs(actualX - expectedX) <= Tolerance;
                    bool yMatch = Math.Abs(actualY - expectedY) <= Tolerance;

                    if (!xMatch || !yMatch)
                    {
                        allMatch = false;
                        Console.WriteLine($"Point {i + 1} mismatch:");
                        Console.WriteLine($"  Expected: X={expectedX}, Y={expectedY}");
                        Console.WriteLine($"  Actual:   X={actualX}, Y={actualY}");
                    }
                    else
                    {
                        Console.WriteLine($"Point {i + 1} matches: X={actualX}, Y={actualY}");
                    }
                }

                // Save the workbook for visual inspection (optional)
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to: {outputPath}");

                if (allMatch)
                {
                    Console.WriteLine("All connection points match the expected configuration.");
                    return 0;
                }
                else
                {
                    Console.WriteLine("One or more connection points did not match the expected configuration.");
                    return 3;
                }
            }
            catch (JsonException jsonEx)
            {
                Console.WriteLine($"JSON parsing error: {jsonEx.Message}");
                return 5;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                return 99;
            }
        }

        // Helper method to load and deserialize the config file
        private static Config LoadConfig(string path)
        {
            if (!File.Exists(path))
                throw new FileNotFoundException($"Config file not found at path: {path}");

            string json = File.ReadAllText(path);
            var options = new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true,
                ReadCommentHandling = JsonCommentHandling.Skip,
                AllowTrailingCommas = true
            };
            return JsonSerializer.Deserialize<Config>(json, options);
        }
    }
}
