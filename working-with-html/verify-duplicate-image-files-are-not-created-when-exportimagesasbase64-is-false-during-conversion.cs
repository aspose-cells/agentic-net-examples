// Title: C# verification that Aspose.Cells HTML export with ExportImagesAsBase64=false does not generate duplicate image files
// Common Searches: how to ensure Aspose.Cells HTML export creates a single image file for repeated pictures in C# | Aspose.Cells ExportImagesAsBase64 false duplicate image file check example | C# code to compare generated HTML image files for duplicates after workbook.Save | detect duplicate external images when saving Excel to HTML with Aspose.Cells | verify attached files directory does not contain duplicate PNGs in Aspose.Cells export
// Tags: Aspose.Cells HTML external image handling | ExportImagesAsBase64 false deduplication | C# image hash comparison | HTML save options attached files | duplicate image detection using SHA256

using System;
using System.IO;
using System.Collections.Generic;
using System.Security.Cryptography;
using Aspose.Cells;

// The sample creates a temporary PNG, inserts it twice into a workbook, saves the workbook as HTML with ExportImagesAsBase64 set to false (producing external image files), then scans the output folder, computes SHA‑256 hashes for each image, and reports whether any duplicate image files were generated.
class Program
{
    static void Main()
    {
        try
        {
            // Prepare temporary working directories
            string baseTempPath = Path.Combine(Path.GetTempPath(), "AsposeHtmlExportTest");
            string imageTempPath = Path.Combine(baseTempPath, "Images");
            string outputPath = Path.Combine(baseTempPath, "Output");

            CleanupDirectory(baseTempPath);
            Directory.CreateDirectory(imageTempPath);
            Directory.CreateDirectory(outputPath);

            // Create a simple PNG image programmatically (1x1 transparent pixel)
            string sampleImageFile = Path.Combine(imageTempPath, "sample.png");
            CreateSamplePng(sampleImageFile);

            // Create a new workbook and insert the same picture twice
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Ensure the image file exists before adding
            if (File.Exists(sampleImageFile))
            {
                // First picture at A1
                sheet.Pictures.Add(0, 0, sampleImageFile);
                // Second picture at C5 (same source image)
                sheet.Pictures.Add(4, 2, sampleImageFile);
            }
            else
            {
                Console.WriteLine($"Image file not found: {sampleImageFile}");
                return;
            }

            // Configure HTML save options (using HtmlSaveOptions from Aspose.Cells)
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportImagesAsBase64 = false,               // Export as external files
                AttachedFilesDirectory = outputPath,         // Directory where images will be saved
                AttachedFilesUrlPrefix = ""                  // No URL prefix needed for this test
            };

            // Save workbook as HTML
            string htmlFile = Path.Combine(outputPath, "workbook.html");
            try
            {
                workbook.Save(htmlFile, htmlOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving HTML: {ex.Message}");
                return;
            }

            // Verify that duplicate image files are NOT created
            VerifyNoDuplicateImages(outputPath, htmlFile);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // Deletes a directory recursively if it exists
    private static void CleanupDirectory(string path)
    {
        if (Directory.Exists(path))
        {
            try
            {
                Directory.Delete(path, true);
            }
            catch
            {
                // In case of lingering file handles, attempt best‑effort cleanup
                foreach (var file in Directory.GetFiles(path, "*", SearchOption.AllDirectories))
                {
                    try
                    {
                        File.SetAttributes(file, FileAttributes.Normal);
                        File.Delete(file);
                    }
                    catch { }
                }
                Directory.Delete(path, true);
            }
        }
    }

    // Creates a minimal PNG file (1x1 transparent pixel) without System.Drawing
    private static void CreateSamplePng(string filePath)
    {
        // PNG file header for a 1x1 transparent image
        byte[] pngBytes = new byte[]
        {
            0x89,0x50,0x4E,0x47,0x0D,0x0A,0x1A,0x0A,
            0x00,0x00,0x00,0x0D,0x49,0x48,0x44,0x52,
            0x00,0x00,0x00,0x01,0x00,0x00,0x00,0x01,
            0x08,0x06,0x00,0x00,0x00,0x1F,0x15,0xC4,
            0x89,0x00,0x00,0x00,0x0A,0x49,0x44,0x41,
            0x54,0x78,0x9C,0x63,0x60,0x00,0x00,0x00,
            0x02,0x00,0x01,0xE2,0x21,0xBC,0x33,0x00,
            0x00,0x00,0x00,0x49,0x45,0x4E,0x44,0xAE,
            0x42,0x60,0x82
        };
        try
        {
            File.WriteAllBytes(filePath, pngBytes);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample PNG: {ex.Message}");
        }
    }

    // Checks the output directory for duplicate image files (by content hash)
    private static void VerifyNoDuplicateImages(string directory, string htmlFilePath)
    {
        try
        {
            // Gather all files except the generated HTML file
            var imageFiles = new List<string>();
            foreach (var file in Directory.GetFiles(directory))
            {
                if (!string.Equals(Path.GetFullPath(file), Path.GetFullPath(htmlFilePath), StringComparison.OrdinalIgnoreCase))
                {
                    imageFiles.Add(file);
                }
            }

            Console.WriteLine($"Total image files generated: {imageFiles.Count}");

            // Compute SHA256 hash for each file
            var hashMap = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            using (SHA256 sha = SHA256.Create())
            {
                foreach (var imgPath in imageFiles)
                {
                    byte[] hashBytes;
                    using (FileStream fs = File.OpenRead(imgPath))
                    {
                        hashBytes = sha.ComputeHash(fs);
                    }
                    string hashString = BitConverter.ToString(hashBytes).Replace("-", "");

                    if (!hashMap.ContainsKey(hashString))
                    {
                        hashMap[hashString] = new List<string>();
                    }
                    hashMap[hashString].Add(imgPath);
                }
            }

            // Detect duplicates (same hash appearing more than once)
            bool duplicatesFound = false;
            foreach (var kvp in hashMap)
            {
                if (kvp.Value.Count > 1)
                {
                    duplicatesFound = true;
                    Console.WriteLine("Duplicate image content detected:");
                    foreach (var path in kvp.Value)
                    {
                        Console.WriteLine($"  {Path.GetFileName(path)}");
                    }
                }
            }

            if (!duplicatesFound)
            {
                Console.WriteLine("Verification passed: No duplicate image files were created.");
            }
            else
            {
                Console.WriteLine("Verification failed: Duplicate image files were found.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Verification error: {ex.Message}");
        }
    }
}
