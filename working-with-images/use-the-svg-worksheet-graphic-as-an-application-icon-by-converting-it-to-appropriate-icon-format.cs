using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SvgToIconExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                const string iconPath = "worksheet.ico";

                // Create a new workbook and populate it with sample data
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(1.20);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(0.80);
                    sheet.Cells["A4"].PutValue("Total");
                    sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                    // Evaluate formulas
                    workbook.CalculateFormula();

                    // Set rendering options (256x256 PNG)
                    ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Png,
                        OnePagePerSheet = true,
                        HorizontalResolution = 96,
                        VerticalResolution = 96
                    };
                    renderOptions.SetDesiredSize(256, 256, false);

                    // Render worksheet to PNG in memory
                    using (MemoryStream pngStream = new MemoryStream())
                    {
                        SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                        sheetRender.ToImage(0, pngStream);
                        byte[] pngData = pngStream.ToArray();

                        // Convert PNG data to ICO format (single image)
                        WritePngAsIcon(iconPath, pngData, 256, 256);
                        Console.WriteLine($"Icon successfully created at: {Path.GetFullPath(iconPath)}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Writes a PNG byte array to an ICO file containing a single image.
        /// </summary>
        private static void WritePngAsIcon(string filePath, byte[] pngData, int width, int height)
        {
            // ICO header (6 bytes) + directory entry (16 bytes)
            const int headerSize = 6;
            const int dirEntrySize = 16;
            int imageOffset = headerSize + dirEntrySize;

            using (FileStream fs = new FileStream(filePath, FileMode.Create, FileAccess.Write))
            using (BinaryWriter bw = new BinaryWriter(fs))
            {
                // ICONDIR
                bw.Write((ushort)0);               // Reserved
                bw.Write((ushort)1);               // Image type (1 = icon)
                bw.Write((ushort)1);               // Number of images

                // ICONDIRENTRY
                bw.Write((byte)(width == 256 ? 0 : width));   // Width (0 = 256)
                bw.Write((byte)(height == 256 ? 0 : height)); // Height (0 = 256)
                bw.Write((byte)0);                // Color palette count (0 if no palette)
                bw.Write((byte)0);                // Reserved
                bw.Write((ushort)1);              // Color planes
                bw.Write((ushort)32);             // Bits per pixel
                bw.Write((uint)pngData.Length);   // Size of PNG data
                bw.Write((uint)imageOffset);      // Offset of PNG data from beginning of file

                // PNG image data
                bw.Write(pngData);
            }
        }
    }
}