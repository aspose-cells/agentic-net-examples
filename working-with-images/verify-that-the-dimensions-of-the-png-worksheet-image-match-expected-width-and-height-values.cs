using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace VerifyWorksheetImageDimensions
{
    class Program
    {
        static int Main(string[] args)
        {
            // Expected dimensions (in pixels). Adjust as needed.
            const int expectedWidth = 800;
            const int expectedHeight = 600;

            // Input workbook and output image paths.
            const string workbookPath = "input.xlsx";
            const string imagePath = "worksheet_page0.png";

            try
            {
                // Validate input workbook existence.
                if (!File.Exists(workbookPath))
                {
                    Console.Error.WriteLine($"Error: Workbook file \"{workbookPath}\" does not exist.");
                    return 1;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Worksheet sheet = workbook.Worksheets[0]; // Use the first worksheet.

                // Configure image rendering options.
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png
                };
                // Force the exact size we expect (do not keep aspect ratio).
                options.SetDesiredSize(expectedWidth, expectedHeight, false);

                // Render the first page of the worksheet to a PNG file.
                SheetRender renderer = new SheetRender(sheet, options);
                renderer.ToImage(0, imagePath);

                // Verify that the image file was created.
                if (!File.Exists(imagePath))
                {
                    Console.Error.WriteLine($"Error: Failed to create image file \"{imagePath}\".");
                    return 2;
                }

                // Obtain actual dimensions from the PNG file header.
                (int actualWidth, int actualHeight) = GetPngDimensions(imagePath);

                Console.WriteLine($"Rendered image dimensions: {actualWidth}x{actualHeight} pixels.");
                Console.WriteLine($"Expected image dimensions: {expectedWidth}x{expectedHeight} pixels.");

                bool widthMatches = actualWidth == expectedWidth;
                bool heightMatches = actualHeight == expectedHeight;

                if (widthMatches && heightMatches)
                {
                    Console.WriteLine("Success: Image dimensions match the expected values.");
                    return 0; // Success exit code.
                }
                else
                {
                    Console.Error.WriteLine("Failure: Image dimensions do NOT match the expected values.");
                    if (!widthMatches)
                        Console.Error.WriteLine($" - Width mismatch (actual: {actualWidth}, expected: {expectedWidth})");
                    if (!heightMatches)
                        Console.Error.WriteLine($" - Height mismatch (actual: {actualHeight}, expected: {expectedHeight})");
                    return 3; // Dimension mismatch exit code.
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unhandled exception: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                return 99; // General failure exit code.
            }
        }

        /// <summary>
        /// Reads the width and height from a PNG file header.
        /// </summary>
        /// <param name="filePath">Path to the PNG file.</param>
        /// <returns>Tuple containing width and height in pixels.</returns>
        private static (int width, int height) GetPngDimensions(string filePath)
        {
            // PNG file format: https://www.w3.org/TR/PNG/#5PNG-file-signature
            // After the 8‑byte signature, the first chunk must be IHDR.
            // IHDR data: width (4 bytes, big‑endian), height (4 bytes, big‑endian).
            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            using (BinaryReader br = new BinaryReader(fs))
            {
                // Verify PNG signature.
                byte[] signature = br.ReadBytes(8);
                byte[] expectedSignature = new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 };
                for (int i = 0; i < 8; i++)
                {
                    if (signature[i] != expectedSignature[i])
                        throw new InvalidDataException("File is not a valid PNG image.");
                }

                // Read the IHDR chunk length and type.
                uint ihdrLength = ReadBigEndianUInt32(br);
                string ihdrType = new string(br.ReadChars(4));
                if (ihdrType != "IHDR")
                    throw new InvalidDataException("PNG IHDR chunk not found where expected.");

                // Read width and height.
                uint width = ReadBigEndianUInt32(br);
                uint height = ReadBigEndianUInt32(br);

                return ((int)width, (int)height);
            }
        }

        /// <summary>
        /// Reads a 4‑byte unsigned integer in big‑endian order.
        /// </summary>
        private static uint ReadBigEndianUInt32(BinaryReader br)
        {
            byte[] bytes = br.ReadBytes(4);
            if (bytes.Length != 4)
                throw new EndOfStreamException("Unexpected end of stream while reading uint32.");
            return ((uint)bytes[0] << 24) |
                   ((uint)bytes[1] << 16) |
                   ((uint)bytes[2] << 8) |
                   bytes[3];
        }
    }
}