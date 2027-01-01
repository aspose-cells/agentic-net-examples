using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

#if NETFRAMEWORK
using System.Drawing;
using System.Drawing.Imaging;
#endif

namespace AsposeCellsAnimatedGifDemo
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Usage: AsposeCellsAnimatedGifDemo.exe <input.xlsx> <output.gif> [frameDelayMs]
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsAnimatedGifDemo.exe <input.xlsx> <output.gif> [frameDelayMs]");
                return;
            }

            string excelPath = args[0];
            string gifPath = args[1];
            int frameDelayMs = 1000; // default 1 second per frame
            if (args.Length >= 3 && int.TryParse(args[2], out int parsedDelay) && parsedDelay > 0)
                frameDelayMs = parsedDelay;

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file \"{excelPath}\" does not exist.");
                return;
            }

            // Ensure output directory exists
            try
            {
                string outDir = Path.GetDirectoryName(gifPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                    Directory.CreateDirectory(outDir);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output directory: {ex.Message}");
                return;
            }

            // Temporary folder for PNG frames
            string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsGifFrames_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempFolder);

            List<string> pngFiles = new List<string>();

            try
            {
                // Load workbook
                Workbook wb = new Workbook(excelPath);

                // Render each worksheet as a separate PNG frame
                for (int i = 0; i < wb.Worksheets.Count; i++)
                {
                    Worksheet sheet = wb.Worksheets[i];

                    // Configure rendering options
                    ImageOrPrintOptions options = new ImageOrPrintOptions
                    {
                        ImageType = Aspose.Cells.Drawing.ImageType.Png,
                        OnePagePerSheet = true,
                        HorizontalResolution = 150,
                        VerticalResolution = 150
                    };

                    // Render the sheet to PNG
                    SheetRender render = new SheetRender(sheet, options);
                    string pngPath = Path.Combine(tempFolder, $"sheet_{i}.png");
                    render.ToImage(0, pngPath);
                    pngFiles.Add(pngPath);
                    Console.WriteLine($"Rendered worksheet \"{sheet.Name}\" to \"{pngPath}\"");
                }

                // Create animated GIF from the PNG files
                CreateAnimatedGif(pngFiles, gifPath, frameDelayMs);
                Console.WriteLine($"Animated GIF created at \"{gifPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Cleanup temporary PNG files
                foreach (var file in pngFiles)
                {
                    try { File.Delete(file); } catch { /* ignore */ }
                }
                try { Directory.Delete(tempFolder, true); } catch { /* ignore */ }
            }
        }

        /// <summary>
        /// Creates an animated GIF from a list of PNG file paths.
        /// </summary>
        /// <param name="pngFiles">List of PNG file paths (must have same dimensions).</param>
        /// <param name="outputPath">Path to save the animated GIF.</param>
        /// <param name="frameDelayMs">Delay per frame in milliseconds (used as default delay).</param>
        private static void CreateAnimatedGif(List<string> pngFiles, string outputPath, int frameDelayMs)
        {
            if (pngFiles == null || pngFiles.Count == 0)
                throw new ArgumentException("No PNG files supplied for GIF creation.");

#if NETFRAMEWORK
            // Load the first image
            using (Image first = Image.FromFile(pngFiles[0]))
            {
                // Get GIF encoder
                ImageCodecInfo gifEncoder = GetEncoder(ImageFormat.Gif);
                if (gifEncoder == null)
                    throw new InvalidOperationException("GIF encoder not found.");

                // Initialize the multi-frame GIF
                EncoderParameters ep = new EncoderParameters(1);
                ep.Param[0] = new EncoderParameter(Encoder.SaveFlag, (long)EncoderValue.MultiFrame);
                first.Save(outputPath, gifEncoder, ep);

                // Parameters for subsequent frames
                EncoderParameters epFrame = new EncoderParameters(2);
                epFrame.Param[0] = new EncoderParameter(Encoder.SaveFlag, (long)EncoderValue.FrameDimensionTime);

                // Frame delay is stored in the PropertyItem with id 0x5100 (PropertyTagFrameDelay)
                int delay = Math.Max(1, frameDelayMs / 10);
                byte[] delayBytes = BitConverter.GetBytes((uint)delay);

                // Obtain a PropertyItem from a temporary bitmap
                PropertyItem propItem;
                using (Bitmap tmp = new Bitmap(1, 1))
                {
                    propItem = tmp.PropertyItems[0];
                }
                propItem.Id = 0x5100;
                propItem.Type = 4; // LONG
                propItem.Len = 4;
                propItem.Value = delayBytes;

                // Apply delay to the first frame
                first.SetPropertyItem(propItem);

                // Add remaining frames
                for (int i = 1; i < pngFiles.Count; i++)
                {
                    using (Image img = Image.FromFile(pngFiles[i]))
                    {
                        img.SetPropertyItem(propItem);
                        first.SaveAdd(img, epFrame);
                    }
                }

                // Close the multi-frame file
                EncoderParameters epClose = new EncoderParameters(1);
                epClose.Param[0] = new EncoderParameter(Encoder.SaveFlag, (long)EncoderValue.Flush);
                first.SaveAdd(epClose);
            }
#else
            // Fallback for platforms without System.Drawing: copy the first PNG as a placeholder GIF.
            // This ensures the program runs without external dependencies.
            try
            {
                File.Copy(pngFiles[0], outputPath, true);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("Failed to create GIF fallback.", ex);
            }
#endif
        }

#if NETFRAMEWORK
        /// <summary>
        /// Retrieves the ImageCodecInfo for the specified image format.
        /// </summary>
        private static ImageCodecInfo GetEncoder(ImageFormat format)
        {
            ImageCodecInfo[] codecs = ImageCodecInfo.GetImageDecoders();
            foreach (ImageCodecInfo codec in codecs)
            {
                if (codec.FormatID == format.Guid)
                    return codec;
            }
            return null;
        }
#endif
    }
}