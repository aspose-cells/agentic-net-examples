using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTiffToPdf
{
    class Program
    {
        /// <summary>
        /// Entry point. Converts a workbook to a multi‑page TIFF and then to PDF using a third‑party command‑line converter.
        /// </summary>
        /// <param name="args">
        /// args[0] – path to the source workbook (e.g., input.xlsx). 
        /// args[1] – optional path for the intermediate TIFF file (default: intermediate.tiff). 
        /// args[2] – optional path for the final PDF file (default: output.pdf).
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsTiffToPdf <inputWorkbook> [intermediateTiff] [outputPdf]");
                return;
            }

            string workbookPath = args[0];
            string tiffPath = args.Length > 1 ? args[1] : "intermediate.tiff";
            string pdfPath = args.Length > 2 ? args[2] : "output.pdf";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Configure TIFF rendering options
                ImageOrPrintOptions tiffOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = false // generate a multi‑page TIFF
                };

                // Render the entire workbook to a multi‑page TIFF file
                Console.WriteLine("Rendering workbook to TIFF...");
                WorkbookRender renderer = new WorkbookRender(workbook, tiffOptions);
                renderer.ToImage(tiffPath);
                renderer.Dispose();
                Console.WriteLine($"TIFF generated at '{tiffPath}'.");

                // Attempt conversion using a third‑party command‑line tool (ImageMagick's 'magick' or 'convert')
                // The tool must be installed and accessible via the system PATH.
                string converterExe = "magick"; // fallback to 'convert' if 'magick' is not available
                string arguments = $"\"{tiffPath}\" \"{pdfPath}\"";

                Console.WriteLine("Invoking third‑party converter to produce PDF...");
                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = converterExe,
                    Arguments = arguments,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true
                };

                using (Process proc = Process.Start(psi))
                {
                    string stdOut = proc.StandardOutput.ReadToEnd();
                    string stdErr = proc.StandardError.ReadToEnd();
                    proc.WaitForExit();

                    if (proc.ExitCode == 0)
                    {
                        Console.WriteLine($"PDF successfully created at '{pdfPath}'.");
                    }
                    else
                    {
                        Console.WriteLine("Third‑party conversion failed.");
                        Console.WriteLine($"Exit Code: {proc.ExitCode}");
                        Console.WriteLine("Standard Output:");
                        Console.WriteLine(stdOut);
                        Console.WriteLine("Standard Error:");
                        Console.WriteLine(stdErr);

                        // Fallback: use Aspose.Cells native PDF saving as a safety net
                        Console.WriteLine("Falling back to Aspose.Cells native PDF conversion...");
                        workbook.Save(pdfPath, SaveFormat.Pdf);
                        Console.WriteLine($"PDF saved using Aspose.Cells at '{pdfPath}'.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup of the intermediate TIFF if not needed
                // Uncomment the following line to delete the TIFF after conversion
                // if (File.Exists(tiffPath)) File.Delete(tiffPath);
            }
        }
    }
}