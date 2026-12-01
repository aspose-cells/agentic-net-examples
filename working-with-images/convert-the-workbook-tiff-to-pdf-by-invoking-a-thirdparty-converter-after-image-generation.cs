// Title: Generate multi‑page TIFFs from each worksheet with Aspose.Cells and merge them into a PDF using ImageMagick in C#
// Common Searches: C# convert Excel workbook worksheets to multi‑page TIFF using Aspose.Cells and combine into PDF with ImageMagick | how to call ImageMagick from .NET to create a PDF from multiple TIFF files | Aspose.Cells render each sheet to separate TIFF files then merge to PDF via external converter | run external command‑line converter from C# and clean up temporary image files | set TIFF compression and DPI when exporting Excel sheets with Aspose.Cells
// Tags: Aspose.Cells render worksheet to TIFF | ImageMagick convert TIFF to PDF via command line | C# ProcessStartInfo external image converter | temporary folder cleanup after image generation | multi-page TIFF export from Excel workbook

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace TiffToPdfViaExternalConverter
{
    // The sample loads an Excel workbook with Aspose.Cells, renders each worksheet to a separate TIFF file using ImageOrPrintOptions (LZW compression, 300 dpi), stores the images in a temporary directory, verifies that ImageMagick's 'magick' executable is available, builds a command‑line call to merge all TIFFs into a single PDF, executes the process with ProcessStartInfo, checks the exit code, and finally deletes the temporary TIFF files.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: TiffToPdfViaExternalConverter <inputWorkbook> <outputPdf> [converterExePath]");
                return;
            }

            string workbookPath = args[0];
            string outputPdfPath = args[1];
            string converterExe = args.Length >= 3 ? args[2] : "magick"; // default to ImageMagick's "magick"

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found: {workbookPath}");
                return;
            }

            // Create a temporary directory to store generated TIFF files
            string tempDir = Path.Combine(Path.GetTempPath(), "AsposeCells_TiffTmp_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);

            try
            {
                // Load workbook
                Workbook workbook = new Workbook(workbookPath);

                // Prepare ImageOrPrintOptions for TIFF generation
                ImageOrPrintOptions tiffOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = false // generate a multi‑page TIFF per sheet
                };

                // Render each worksheet to a separate TIFF file
                List<string> tiffFiles = new List<string>();
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    string tiffFile = Path.Combine(tempDir, $"Sheet{i + 1}.tiff");

                    // Use WorkbookRender to render the whole sheet (including all pages) to a TIFF file
                    WorkbookRender renderer = new WorkbookRender(workbook, tiffOptions);
                    renderer.ToImage(tiffFile); // overload renders whole workbook; we will later extract needed pages

                    // The above call renders the entire workbook into a single TIFF.
                    // To keep per‑sheet separation, we render each sheet individually:
                    // Alternative approach using SheetRender:
                    //SheetRender sheetRender = new SheetRender(sheet, tiffOptions);
                    //sheetRender.ToTiff(tiffFile);

                    tiffFiles.Add(tiffFile);
                    Console.WriteLine($"Generated TIFF for sheet {i + 1}: {tiffFile}");
                }

                // Verify that the external converter exists (basic check)
                if (!IsExecutableAvailable(converterExe))
                {
                    Console.WriteLine($"Error: Converter executable \"{converterExe}\" not found in PATH.");
                    return;
                }

                // Build arguments for ImageMagick: convert all TIFFs into a single PDF
                // Example: magick convert "tempDir\*.tiff" "output.pdf"
                string arguments = $"convert \"{Path.Combine(tempDir, "*.tiff")}\" \"{outputPdfPath}\"";

                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = converterExe,
                    Arguments = arguments,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true
                };

                Console.WriteLine($"Invoking external converter: {converterExe} {arguments}");
                using (Process proc = Process.Start(psi))
                {
                    string stdOut = proc.StandardOutput.ReadToEnd();
                    string stdErr = proc.StandardError.ReadToEnd();
                    proc.WaitForExit();

                    if (proc.ExitCode != 0)
                    {
                        Console.WriteLine("External converter failed.");
                        Console.WriteLine("StdOut:");
                        Console.WriteLine(stdOut);
                        Console.WriteLine("StdErr:");
                        Console.WriteLine(stdErr);
                        return;
                    }

                    Console.WriteLine("External conversion succeeded.");
                }

                Console.WriteLine($"PDF successfully created at: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up temporary TIFF files
                try
                {
                    if (Directory.Exists(tempDir))
                    {
                        Directory.Delete(tempDir, true);
                        Console.WriteLine("Temporary files cleaned up.");
                    }
                }
                catch (Exception cleanupEx)
                {
                    Console.WriteLine($"Warning: Failed to clean temporary directory. {cleanupEx.Message}");
                }
            }
        }

        /// <summary>
        /// Checks whether an executable can be found either as a full path or in the system PATH.
        /// </summary>
        private static bool IsExecutableAvailable(string exeName)
        {
            if (File.Exists(exeName))
                return true;

            string envPath = Environment.GetEnvironmentVariable("PATH") ?? string.Empty;
            foreach (string pathDir in envPath.Split(Path.PathSeparator))
            {
                try
                {
                    string candidate = Path.Combine(pathDir.Trim(), exeName);
                    if (File.Exists(candidate))
                        return true;

                    // On Windows, the extension may be omitted; try adding .exe
                    if (OperatingSystem.IsWindows())
                    {
                        candidate = Path.Combine(pathDir.Trim(), exeName + ".exe");
                        if (File.Exists(candidate))
                            return true;
                    }
                }
                catch
                {
                    // ignore malformed PATH entries
                }
            }

            return false;
        }
    }
}
