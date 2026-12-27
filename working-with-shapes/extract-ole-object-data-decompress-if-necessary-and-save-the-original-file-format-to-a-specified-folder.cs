using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectExtractor
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Usage: OleObjectExtractor.exe <inputExcelFile> <outputFolder>
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect arguments.");
                Console.WriteLine("Usage: OleObjectExtractor.exe <inputExcelFile> <outputFolder>");
                return;
            }

            string inputPath = args[0];
            string outputFolder = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Ensure output folder exists
                Directory.CreateDirectory(outputFolder);

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{Path.GetFileName(inputPath)}\" loaded successfully.");

                int extractedCount = 0;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    OleObjectCollection oleObjects = sheet.OleObjects;
                    if (oleObjects == null || oleObjects.Count == 0)
                        continue;

                    Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {oleObjects.Count} OLE object(s).");

                    for (int i = 0; i < oleObjects.Count; i++)
                    {
                        OleObject ole = oleObjects[i];
                        try
                        {
                            // Get raw OLE data
                            byte[] rawData = ole.ObjectData;
                            if (rawData == null || rawData.Length == 0)
                            {
                                Console.WriteLine($"  OLE #{i + 1}: No data found, skipping.");
                                continue;
                            }

                            // Determine file extension based on the stored format type
                            string extension = GetExtensionFromFormat(ole.FileFormatType);
                            if (string.IsNullOrEmpty(extension))
                                extension = ".bin"; // fallback

                            // Build a safe file name
                            string label = string.IsNullOrWhiteSpace(ole.Label) ? $"OleObject_{i + 1}" : ole.Label;
                            string safeLabel = MakeFileNameSafe(label);
                            string outputPath = Path.Combine(outputFolder, $"{safeLabel}{extension}");

                            // Decompress if needed
                            byte[] finalData = DecompressIfNeeded(rawData);

                            // Write to disk
                            File.WriteAllBytes(outputPath, finalData);
                            Console.WriteLine($"  OLE #{i + 1}: Saved to \"{outputPath}\" ({finalData.Length} bytes).");
                            extractedCount++;
                        }
                        catch (Exception exOle)
                        {
                            Console.WriteLine($"  OLE #{i + 1}: Failed to extract. Reason: {exOle.Message}");
                        }
                    }
                }

                Console.WriteLine($"Extraction completed. Total objects saved: {extractedCount}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }

        /// <summary>
        /// Returns a file extension (including leading dot) for a given FileFormatType.
        /// </summary>
        private static string GetExtensionFromFormat(FileFormatType format)
        {
            try
            {
                // Use the enum name as the basis for the extension.
                // Example: Xlsx -> .xlsx, Doc -> .doc
                string ext = "." + format.ToString().ToLowerInvariant();

                // Some enum names may contain the word "Unknown" or similar; treat those as binary.
                if (string.IsNullOrWhiteSpace(ext) || ext == ".unknown")
                    return ".bin";

                return ext;
            }
            catch
            {
                return ".bin";
            }
        }

        /// <summary>
        /// Removes characters that are illegal in Windows file names.
        /// </summary>
        private static string MakeFileNameSafe(string name)
        {
            var invalid = Path.GetInvalidFileNameChars();
            var safe = new string(name.Where(ch => !invalid.Contains(ch)).ToArray());
            return string.IsNullOrWhiteSpace(safe) ? "UnnamedOleObject" : safe;
        }

        /// <summary>
        /// Detects common compression signatures and returns decompressed data.
        /// Supports ZIP (PK) and GZIP (1F 8B) containers.
        /// If data is not compressed, returns the original array.
        /// </summary>
        private static byte[] DecompressIfNeeded(byte[] data)
        {
            if (data == null || data.Length < 4)
                return data; // too small to be compressed

            // ZIP signature: 0x50 0x4B
            if (data[0] == 0x50 && data[1] == 0x4B)
            {
                using (var ms = new MemoryStream(data))
                using (var archive = new ZipArchive(ms, ZipArchiveMode.Read))
                {
                    var entry = archive.Entries.FirstOrDefault();
                    if (entry == null)
                        throw new InvalidDataException("ZIP archive contains no entries.");

                    using (var entryStream = entry.Open())
                    using (var outMs = new MemoryStream())
                    {
                        entryStream.CopyTo(outMs);
                        return outMs.ToArray();
                    }
                }
            }

            // GZIP signature: 0x1F 0x8B
            if (data[0] == 0x1F && data[1] == 0x8B)
            {
                using (var ms = new MemoryStream(data))
                using (var gzip = new GZipStream(ms, CompressionMode.Decompress))
                using (var outMs = new MemoryStream())
                {
                    gzip.CopyTo(outMs);
                    return outMs.ToArray();
                }
            }

            // Not a recognized compression format – return original
            return data;
        }
    }
}