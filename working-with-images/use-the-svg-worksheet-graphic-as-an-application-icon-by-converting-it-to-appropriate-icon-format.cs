using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SvgIconConverter
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            const string workbookPath = "SampleWorkbook.xlsx";   // source workbook containing the SVG graphic
            const string svgOutputPath = "WorksheetGraphic.svg";
            const string pngTempPath = "WorksheetGraphic.png";
            const string iconOutputPath = "ApplicationIcon.ico";

            // Verify the source workbook exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file \"{workbookPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Worksheet sheet = workbook.Worksheets[0]; // we will use the first worksheet

                // ------------------------------------------------------------
                // 1. Export the worksheet (which contains the SVG graphic) to SVG
                // ------------------------------------------------------------
                ImageOrPrintOptions svgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true
                };

                // Render the worksheet to SVG and save to file
                SheetRender svgRenderer = new SheetRender(sheet, svgOptions);
                using (FileStream svgStream = new FileStream(svgOutputPath, FileMode.Create, FileAccess.Write))
                {
                    // Render the first (and only) page
                    svgRenderer.ToImage(0, svgStream);
                }
                Console.WriteLine($"Worksheet exported to SVG: {svgOutputPath}");

                // ------------------------------------------------------------
                // 2. Render the same worksheet to a high‑resolution PNG
                // ------------------------------------------------------------
                ImageOrPrintOptions pngOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                SheetRender pngRenderer = new SheetRender(sheet, pngOptions);
                using (FileStream pngStream = new FileStream(pngTempPath, FileMode.Create, FileAccess.Write))
                {
                    pngRenderer.ToImage(0, pngStream);
                }
                Console.WriteLine($"Worksheet rendered to PNG: {pngTempPath}");

                // ------------------------------------------------------------
                // 3. Convert the PNG to an ICO file (application icon)
                // ------------------------------------------------------------
                CreateIconFromPng(pngTempPath, iconOutputPath);
                Console.WriteLine($"Icon file created: {iconOutputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a simple ICO file that contains a single PNG image.
        /// The PNG is embedded directly; modern Windows versions support this format.
        /// </summary>
        /// <param name="pngPath">Path to the source PNG file.</param>
        /// <param name="icoPath">Path where the ICO file will be saved.</param>
        private static void CreateIconFromPng(string pngPath, string icoPath)
        {
            if (!File.Exists(pngPath))
                throw new FileNotFoundException($"PNG file \"{pngPath}\" not found.");

            byte[] pngData = File.ReadAllBytes(pngPath);
            using (FileStream icoStream = new FileStream(icoPath, FileMode.Create, FileAccess.Write))
            using (BinaryWriter writer = new BinaryWriter(icoStream))
            {
                // ICONDIR header (6 bytes)
                writer.Write((ushort)0);          // Reserved
                writer.Write((ushort)1);          // Image type (1 = icon)
                writer.Write((ushort)1);          // Number of images

                // ICONDIRENTRY (16 bytes)
                writer.Write((byte)0);            // Width 0 = 256
                writer.Write((byte)0);            // Height 0 = 256
                writer.Write((byte)0);            // Color palette count (0 if no palette)
                writer.Write((byte)0);            // Reserved
                writer.Write((ushort)1);          // Color planes
                writer.Write((ushort)32);         // Bits per pixel
                writer.Write(pngData.Length);     // Size of PNG data
                writer.Write(6 + 16);             // Offset of PNG data from beginning of file

                // PNG image data
                writer.Write(pngData);
            }
        }
    }
}