// Title: Create a multi‑page TIFF from an Excel workbook and convert it to PDF using an external command‑line tool with Aspose.Cells for C#
// Common Searches: how to export an entire Excel workbook to a multi‑page TIFF using Aspose.Cells C# | run a third‑party TIFF to PDF converter from C# after generating TIFF with Aspose.Cells | C# code to render all worksheets to a single TIFF file and then convert to PDF via command line | Aspose.Cells generate LZW compressed TIFF and call external PDF converter in .NET | convert Excel workbook to PDF by first creating a TIFF with Aspose.Cells and using an external tool
// Tags: Aspose.Cells render workbook as multi-page TIFF | C# invoke external TIFF to PDF converter | ImageOrPrintOptions LZW compression for TIFF | WorkbookRender generate TIFF from Excel | command-line PDF creation from TIFF in .NET

using System;
using System.IO;
using System.Diagnostics;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTiffToPdf
{
    // The example validates input arguments, loads an Excel file with Aspose.Cells, renders the whole workbook to a multi‑page LZW‑compressed TIFF at 300 dpi using ImageOrPrintOptions, then starts a specified third‑party executable to convert the TIFF to PDF, captures the converter output, and confirms the PDF file was created.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: AsposeCellsTiffToPdf <excelFilePath> <tiffToPdfConverterPath> [outputDirectory]");
                    return;
                }

                string excelPath = args[0];
                string converterPath = args[1];
                string outputDir = args.Length >= 3 ? args[2] : Directory.GetCurrentDirectory();

                // Verify input files and directories
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                    return;
                }

                if (!File.Exists(converterPath))
                {
                    Console.WriteLine($"Error: Converter executable not found at '{converterPath}'.");
                    return;
                }

                if (!Directory.Exists(outputDir))
                {
                    Console.WriteLine($"Error: Output directory does not exist: '{outputDir}'.");
                    return;
                }

                // Prepare output file names
                string tiffPath = Path.Combine(outputDir, Path.GetFileNameWithoutExtension(excelPath) + ".tiff");
                string pdfPath = Path.Combine(outputDir, Path.GetFileNameWithoutExtension(excelPath) + ".pdf");

                // Load the workbook
                Console.WriteLine($"Loading workbook '{excelPath}'...");
                Workbook workbook = new Workbook(excelPath);

                // Configure image options for TIFF generation
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = false // Generate a multi‑page TIFF for the whole workbook
                };

                // Render the entire workbook to a single TIFF file
                Console.WriteLine($"Rendering workbook to TIFF '{tiffPath}'...");
                WorkbookRender renderer = new WorkbookRender(workbook, imgOptions);
                renderer.ToImage(tiffPath); // When ImageType is Tiff, ToImage(string) creates a multi‑page TIFF

                // Verify TIFF creation
                if (!File.Exists(tiffPath))
                {
                    Console.WriteLine("Error: TIFF file was not created.");
                    return;
                }

                // Invoke the third‑party converter
                Console.WriteLine($"Invoking converter '{converterPath}' to create PDF '{pdfPath}'...");
                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = converterPath,
                    Arguments = $"\"{tiffPath}\" \"{pdfPath}\"",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true
                };

                using (Process proc = Process.Start(psi))
                {
                    if (proc == null)
                    {
                        Console.WriteLine("Error: Failed to start the converter process.");
                        return;
                    }

                    // Capture output for diagnostics
                    string stdOut = proc.StandardOutput.ReadToEnd();
                    string stdErr = proc.StandardError.ReadToEnd();

                    proc.WaitForExit();

                    Console.WriteLine("Converter output:");
                    Console.WriteLine(stdOut);

                    if (proc.ExitCode != 0)
                    {
                        Console.WriteLine($"Converter exited with code {proc.ExitCode}.");
                        Console.WriteLine("Error output:");
                        Console.WriteLine(stdErr);
                        return;
                    }
                }

                // Verify PDF creation
                if (File.Exists(pdfPath))
                {
                    Console.WriteLine($"Success: PDF file created at '{pdfPath}'.");
                }
                else
                {
                    Console.WriteLine("Error: PDF file was not created despite a successful converter exit code.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unhandled exception occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
