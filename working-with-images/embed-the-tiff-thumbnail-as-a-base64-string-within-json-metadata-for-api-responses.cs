using System;
using System.IO;
using System.Text;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsThumbnailJson
{
    class Program
    {
        // Simple POCO to hold metadata
        public class WorkbookMetadata
        {
            public string FileName { get; set; }
            public string ThumbnailBase64 { get; set; }
            public DateTime GeneratedOnUtc { get; set; }
        }

        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsThumbnailJson <input_excel_path> [output_json_path]");
                return;
            }

            string inputPath = args[0];
            string outputJsonPath = args.Length > 1 ? args[1] : "metadata.json";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Use the first worksheet for thumbnail generation
                Worksheet sheet = workbook.Worksheets[0];

                // Configure image options for TIFF thumbnail
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    HorizontalResolution = 150, // reasonable thumbnail DPI
                    VerticalResolution = 150,
                    TiffCompression = TiffCompression.CompressionLZW,
                    Transparent = false,
                    // Optional: set a small size via scaling later if needed
                };

                // Render the worksheet to a memory stream
                using (MemoryStream tiffStream = new MemoryStream())
                {
                    SheetRender renderer = new SheetRender(sheet, imgOptions);
                    // Render only the first page (index 0) to the stream
                    renderer.ToImage(0, tiffStream);

                    // Ensure the stream is positioned at the beginning
                    tiffStream.Position = 0;

                    // Convert the TIFF bytes to a Base64 string
                    string base64Thumbnail = Convert.ToBase64String(tiffStream.ToArray());

                    // Build metadata object
                    WorkbookMetadata metadata = new WorkbookMetadata
                    {
                        FileName = Path.GetFileName(inputPath),
                        ThumbnailBase64 = base64Thumbnail,
                        GeneratedOnUtc = DateTime.UtcNow
                    };

                    // Serialize metadata to JSON (indented for readability)
                    JsonSerializerOptions jsonOptions = new JsonSerializerOptions
                    {
                        WriteIndented = true
                    };
                    string json = JsonSerializer.Serialize(metadata, jsonOptions);

                    // Write JSON to the output file
                    File.WriteAllText(outputJsonPath, json, Encoding.UTF8);
                    Console.WriteLine($"Metadata JSON written to \"{outputJsonPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}