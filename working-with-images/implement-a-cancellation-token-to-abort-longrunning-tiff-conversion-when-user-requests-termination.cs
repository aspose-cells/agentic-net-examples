// Title: Implement user‑initiated cancellation for Aspose.Cells TIFF export using CancellationToken and InterruptMonitor in C#
// Common Searches: how to abort Aspose.Cells TIFF conversion with a cancellation token in C# | c# console app cancel long running Aspose.Cells image rendering on user input | using InterruptMonitor to stop Aspose.Cells TIFF export when a key is pressed | handle CellsException interrupted during TIFF export with Aspose.Cells | cancel Aspose.Cells sheet render to TIFF based on user request in .NET
// Tags: Aspose.Cells interrupt monitor for TIFF export | cancellation token integration with Aspose.Cells rendering | abort long-running TIFF conversion Aspose.Cells | handle CellsException interrupted during image rendering | user‑driven cancellation of sheet render to TIFF

using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // Required for ImageType enum

namespace AsposeCellsTiffCancellationDemo
{
    // The example shows a C# console application that loads an Excel workbook, attaches an InterruptMonitor, and configures ImageOrPrintOptions for TIFF output. A CancellationTokenSource is linked to the monitor so that when the user types 'c' the token triggers Interrupt, aborting the long‑running renderer.ToTiff call. The code catches CellsException with the Interrupted code to clean up any partial file and disposes the token source, demonstrating graceful cancellation of Aspose.Cells TIFF conversion.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsTiffCancellationDemo <input.xlsx> <output.tiff>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            // Create a cancellation token source that will be triggered by user input
            var cts = new CancellationTokenSource();

            // Interrupt monitor used by Aspose.Cells to stop long‑running operations
            var interruptMonitor = new InterruptMonitor();

            // When cancellation is requested, interrupt the monitor
            cts.Token.Register(() =>
            {
                Console.WriteLine("Cancellation requested – interrupting the conversion...");
                interruptMonitor.Interrupt();
            });

            // Background task that waits for the user to type 'c' to cancel
            Task.Run(() =>
            {
                Console.WriteLine("Press 'c' then ENTER at any time to cancel the TIFF conversion.");
                while (true)
                {
                    var key = Console.ReadLine();
                    if (key != null && key.Equals("c", StringComparison.OrdinalIgnoreCase))
                    {
                        cts.Cancel();
                        break;
                    }
                }
            });

            try
            {
                // Load the workbook
                var workbook = new Workbook(inputPath);

                // Attach the interrupt monitor
                workbook.InterruptMonitor = interruptMonitor;

                // Configure TIFF conversion options
                var imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                 // Use Aspose.Cells.Drawing.ImageType
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render the first worksheet (adjust as needed)
                var sheet = workbook.Worksheets[0];
                var renderer = new SheetRender(sheet, imgOptions);

                Console.WriteLine("Starting TIFF conversion...");

                // Perform the conversion; this call checks the interrupt monitor periodically
                renderer.ToTiff(outputPath);

                Console.WriteLine($"TIFF conversion completed successfully. File saved to \"{outputPath}\".");
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                Console.WriteLine("The TIFF conversion was interrupted by the user.");

                // Delete any partially created file
                if (File.Exists(outputPath))
                {
                    try { File.Delete(outputPath); } catch { /* ignore */ }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
            finally
            {
                // Clean up the cancellation token source
                cts.Dispose();
            }
        }
    }
}
