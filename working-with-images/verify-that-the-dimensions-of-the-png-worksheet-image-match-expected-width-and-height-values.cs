// Title: Check that a worksheet rendered to PNG with Aspose.Cells matches expected pixel width and height in C#
// Common Searches: C# how to compare expected image dimensions with actual PNG size after rendering an Excel sheet using Aspose.Cells | verify worksheet PNG dimensions programmatically with Aspose.Cells SheetRender | retrieve width and height of a PNG generated from an Excel workbook in .NET | Aspose.Cells render worksheet to PNG and validate image size against given values | read PNG IHDR chunk in C# to get dimensions of a sheet image created by Aspose.Cells
// Tags: Aspose.Cells SheetRender to PNG | C# PNG dimension extraction via IHDR | image size verification for rendered Excel sheets | expected vs actual PNG pixel dimensions | render worksheet as image without System.Drawing

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace VerifyWorksheetImageDimensions
{
    // The sample loads an Excel file (or creates a demo workbook), renders the first worksheet to a PNG using Aspose.Cells SheetRender with ImageOrPrintOptions, reads the PNG's IHDR chunk to obtain its pixel width and height, and then compares those actual dimensions to expected values supplied via command‑line arguments, reporting success or failure.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Resolve input parameters
                // -----------------------------------------------------------------
                string excelPath;
                int expectedWidth;
                int expectedHeight;

                if (args.Length >= 3 &&
                    int.TryParse(args[1], out expectedWidth) &&
                    int.TryParse(args[2], out expectedHeight))
                {
                    excelPath = args[0];
                    Console.WriteLine($"Using user supplied file: {excelPath}");
                    Console.WriteLine($"Expected dimensions: {expectedWidth}x{expectedHeight} pixels");
                }
                else
                {
                    // Create a simple workbook in memory for demonstration purposes
                    Console.WriteLine("Insufficient or invalid arguments supplied. Creating an in‑memory workbook.");
                    Workbook demoWb = new Workbook();
                    Worksheet demoSheet = demoWb.Worksheets[0];
                    demoSheet.Name = "Demo";
                    demoSheet.Cells["A1"].PutValue("Demo data");
                    demoSheet.Cells["B2"].PutValue("More data");

                    // Save to a temporary file so that SheetRender can work with a file path
                    string tempFile = Path.Combine(Path.GetTempPath(), $"Demo_{Guid.NewGuid()}.xlsx");
                    demoWb.Save(tempFile, SaveFormat.Xlsx);
                    excelPath = tempFile;

                    // Render once to obtain the natural size, then use those as expected values
                    (expectedWidth, expectedHeight) = RenderAndGetSize(excelPath, out _);
                    Console.WriteLine($"Derived expected dimensions from rendered image: {expectedWidth}x{expectedHeight} pixels");
                }

                // -----------------------------------------------------------------
                // Render worksheet to PNG and obtain actual dimensions
                // -----------------------------------------------------------------
                (int actualWidth, int actualHeight) = RenderAndGetSize(excelPath, out string outputPngPath);

                // -----------------------------------------------------------------
                // Verification
                // -----------------------------------------------------------------
                bool widthMatches = actualWidth == expectedWidth;
                bool heightMatches = actualHeight == expectedHeight;

                Console.WriteLine($"Rendered image saved to: {outputPngPath}");
                Console.WriteLine($"Actual dimensions: {actualWidth}x{actualHeight} pixels");

                if (widthMatches && heightMatches)
                {
                    Console.WriteLine("SUCCESS: Image dimensions match the expected values.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Image dimensions do NOT match the expected values.");
                    if (!widthMatches)
                        Console.WriteLine($"  Width mismatch: expected {expectedWidth}, got {actualWidth}");
                    if (!heightMatches)
                        Console.WriteLine($"  Height mismatch: expected {expectedHeight}, got {actualHeight}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        /// <param name="excelFilePath">Full path to the source .xlsx/.xls file.</param>
        /// <param name="savedImagePath">Output parameter receiving the full path of the saved PNG.</param>
        /// <returns>Tuple containing (width, height) in pixels.</returns>
        private static (int width, int height) RenderAndGetSize(string excelFilePath, out string savedImagePath)
        {
            try
            {
                // Verify that the source file exists
                if (!File.Exists(excelFilePath))
                    throw new FileNotFoundException("The specified Excel file was not found.", excelFilePath);

                // Load workbook
                Workbook wb = new Workbook(excelFilePath);
                Worksheet sheet = wb.Worksheets[0]; // Use the first worksheet

                // Configure rendering options for PNG
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true // Ensure the whole sheet is rendered to a single image
                };

                // Create SheetRender
                SheetRender renderer = new SheetRender(sheet, options);

                // Render to a temporary PNG file
                string tempPngPath = Path.Combine(Path.GetTempPath(), $"Rendered_{Guid.NewGuid()}.png");
                renderer.ToImage(0, tempPngPath);
                savedImagePath = tempPngPath;

                // Extract dimensions from the PNG file without using System.Drawing
                (int width, int height) = GetPngDimensions(tempPngPath);
                return (width, height);
            }
            catch (Exception ex)
            {
                // Propagate with additional context
                throw new ApplicationException($"Failed to render and obtain image size for '{excelFilePath}'.", ex);
            }
        }

        /// <summary>
        /// Reads PNG header to obtain image width and height.
        /// </summary>
        /// <param name="pngPath">Path to the PNG file.</param>
        /// <returns>Tuple (width, height) in pixels.</returns>
        private static (int width, int height) GetPngDimensions(string pngPath)
        {
            // PNG file format: after 8‑byte signature, the first chunk is IHDR.
            // IHDR data: width (4 bytes, big‑endian), height (4 bytes, big‑endian).
            using (FileStream fs = new FileStream(pngPath, FileMode.Open, FileAccess.Read))
            using (BinaryReader br = new BinaryReader(fs))
            {
                // Verify PNG signature
                byte[] signature = br.ReadBytes(8);
                if (signature.Length != 8 ||
                    signature[0] != 0x89 || signature[1] != 0x50 || signature[2] != 0x4E ||
                    signature[3] != 0x47 || signature[4] != 0x0D || signature[5] != 0x0A ||
                    signature[6] != 0x1A || signature[7] != 0x0A)
                {
                    throw new InvalidDataException("File is not a valid PNG image.");
                }

                // Read IHDR chunk length and type
                uint ihdrLength = ReadBigEndianUInt32(br);
                string ihdrType = new string(br.ReadChars(4));
                if (ihdrType != "IHDR")
                    throw new InvalidDataException("PNG IHDR chunk not found where expected.");

                // Read width and height (big‑endian)
                uint width = ReadBigEndianUInt32(br);
                uint height = ReadBigEndianUInt32(br);

                return ((int)width, (int)height);
            }
        }

        private static uint ReadBigEndianUInt32(BinaryReader br)
        {
            byte[] bytes = br.ReadBytes(4);
            if (bytes.Length != 4)
                throw new EndOfStreamException("Unexpected end of stream while reading UInt32.");
            if (BitConverter.IsLittleEndian)
                Array.Reverse(bytes);
            return BitConverter.ToUInt32(bytes, 0);
        }
    }
}
