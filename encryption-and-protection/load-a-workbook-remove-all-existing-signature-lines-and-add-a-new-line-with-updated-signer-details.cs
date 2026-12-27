using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RemoveAndAddSignatureLine
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (can be supplied via command‑line arguments)
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found -> {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded: {inputPath}");

                // ------------------------------------------------------------
                // 1. Remove all existing signature lines from every worksheet
                // ------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    // Collect indices of pictures that contain a SignatureLine
                    List<int> indicesToRemove = new List<int>();
                    for (int i = 0; i < ws.Pictures.Count; i++)
                    {
                        Picture pic = ws.Pictures[i];
                        if (pic.SignatureLine != null)
                        {
                            indicesToRemove.Add(i);
                        }
                    }

                    // Remove pictures in reverse order to keep indices valid
                    for (int i = indicesToRemove.Count - 1; i >= 0; i--)
                    {
                        ws.Pictures.RemoveAt(indicesToRemove[i]);
                    }

                    if (indicesToRemove.Count > 0)
                    {
                        Console.WriteLine($"Removed {indicesToRemove.Count} signature line(s) from worksheet \"{ws.Name}\".");
                    }
                }

                // ------------------------------------------------------------
                // 2. Add a new signature line with updated signer details
                // ------------------------------------------------------------
                // We'll add the signature line to the first worksheet (you can change this)
                Worksheet targetSheet = workbook.Worksheets[0];

                // Minimal 1x1 pixel PNG (transparent) – required because a SignatureLine
                // must be attached to a Picture object.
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

                using (MemoryStream ms = new MemoryStream(pngBytes))
                {
                    // Add the picture (the picture will be placed at cell A1)
                    int pictureIndex = targetSheet.Pictures.Add(0, 0, ms);
                    Picture signaturePicture = targetSheet.Pictures[pictureIndex];

                    // Create and configure the signature line
                    SignatureLine sigLine = new SignatureLine
                    {
                        Signer = "Alice Smith",
                        Title = "Approved Document",
                        Email = "alice.smith@example.com",
                        IsLine = true,
                        ShowSignedDate = true,
                        AllowComments = true
                    };

                    // Attach the signature line to the picture
                    signaturePicture.SignatureLine = sigLine;

                    Console.WriteLine($"Added new signature line to worksheet \"{targetSheet.Name}\".");
                }

                // ------------------------------------------------------------
                // 3. Save the modified workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}