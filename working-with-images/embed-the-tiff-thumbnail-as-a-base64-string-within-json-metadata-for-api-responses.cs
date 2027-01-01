using System;
using System.IO;
using System.Text;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsThumbnailJson
{
    // Simple POCO to hold the JSON metadata
    public class WorkbookMetadata
    {
        public string FileName { get; set; }
        public string SheetName { get; set; }
        public int PageCount { get; set; }
        public string ThumbnailBase64 { get; set; }
    }

    class Program
    {
        static int Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine input Excel file path
            // ------------------------------------------------------------
            string inputPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Default fallback – adjust as needed
                inputPath = "input.xlsx";
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: No input file specified and default file '{inputPath}' does not exist.");
                    return 1;
                }
            }

            // ------------------------------------------------------------
            // 2. Load workbook
            // ------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error loading workbook '{inputPath}': {ex.Message}");
                return 1;
            }

            // ------------------------------------------------------------
            // 3. Prepare rendering options for a TIFF thumbnail
            // ------------------------------------------------------------
            ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Tiff,
                TiffCompression = TiffCompression.CompressionLZW,
                HorizontalResolution = 150, // reasonable thumbnail DPI
                VerticalResolution = 150,
                Transparent = true,
                // Optional: reduce size for thumbnail
                // You could also set ImageSize if needed
            };

            // ------------------------------------------------------------
            // 4. Render the first worksheet (or any specific sheet) to TIFF in memory
            // ------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            SheetRender sheetRender = new SheetRender(sheet, renderOptions);
            int pageCount = sheetRender.PageCount; // total pages for the sheet

            // Render only the first page (most thumbnails use the first page)
            byte[] tiffBytes;
            try
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    sheetRender.ToImage(0, ms);
                    tiffBytes = ms.ToArray();
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error rendering TIFF thumbnail: {ex.Message}");
                return 1;
            }

            // ------------------------------------------------------------
            // 5. Convert TIFF bytes to Base64 string
            // ------------------------------------------------------------
            string base64Thumbnail = Convert.ToBase64String(tiffBytes);

            // ------------------------------------------------------------
            // 6. Build metadata object
            // ------------------------------------------------------------
            WorkbookMetadata metadata = new WorkbookMetadata
            {
                FileName = Path.GetFileName(inputPath),
                SheetName = sheet.Name,
                PageCount = pageCount,
                ThumbnailBase64 = base64Thumbnail
            };

            // ------------------------------------------------------------
            // 7. Serialize metadata to JSON (indented for readability)
            // ------------------------------------------------------------
            string jsonOutput;
            try
            {
                JsonSerializerOptions jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                };
                jsonOutput = JsonSerializer.Serialize(metadata, jsonOptions);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error serializing JSON: {ex.Message}");
                return 1;
            }

            // ------------------------------------------------------------
            // 8. Write JSON to file (metadata.json) next to the input file
            // ------------------------------------------------------------
            string jsonPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? ".", "metadata.json");
            try
            {
                File.WriteAllText(jsonPath, jsonOutput, Encoding.UTF8);
                Console.WriteLine($"Metadata JSON written to: {jsonPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error writing JSON file: {ex.Message}");
                return 1;
            }

            // ------------------------------------------------------------
            // 9. Optional: also output the raw TIFF file for verification
            // ------------------------------------------------------------
            string tiffPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? ".", "thumbnail.tiff");
            try
            {
                File.WriteAllBytes(tiffPath, tiffBytes);
                Console.WriteLine($"Thumbnail TIFF written to: {tiffPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error writing TIFF file: {ex.Message}");
                // Not a fatal error – continue
            }

            return 0;
        }
    }
}