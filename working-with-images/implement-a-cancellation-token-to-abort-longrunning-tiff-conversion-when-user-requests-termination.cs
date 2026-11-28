// Title: Implement a user‑controlled CancellationToken to abort a long‑running Aspose.Cells TIFF export in C#
// Common Searches: how to abort Aspose.Cells ToTiff conversion with a cancellation token in C# | using InterruptMonitor to stop TIFF rendering when user presses a key | c# example for cancelling long running Aspose.Cells image export | handle user‑initiated cancellation of Excel to TIFF conversion with Aspose.Cells | delete partial TIFF file after cancellation in Aspose.Cells C#
// Tags: cancellation token integration with Aspose.Cells rendering | InterruptMonitor for TIFF conversion cancellation | Aspose.Cells ToTiff abort handling | CellsException Interrupted handling | partial output cleanup Aspose.Cells TIFF

using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTiffCancellationDemo
{
    // The sample loads an Excel workbook, sets up an InterruptMonitor, and registers a CancellationToken that triggers the monitor when the user types 'c'. It then renders the first worksheet to a TIFF file using ImageOrPrintOptions. If cancellation occurs, a CellsException with code Interrupted is caught, the partially written TIFF file is removed, and informative messages are displayed.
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

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Create a cancellation token source that will be triggered by user input
            using var cts = new CancellationTokenSource();

            // Start a background task that listens for the 'c' key to cancel the operation
            Task.Run(() =>
            {
                Console.WriteLine("Press 'c' then ENTER at any time to cancel the TIFF conversion.");
                while (true)
                {
                    string line = Console.ReadLine();
                    if (line != null && line.Equals("c", StringComparison.OrdinalIgnoreCase))
                    {
                        Console.WriteLine("Cancellation requested by user.");
                        cts.Cancel();
                        break;
                    }
                }
            });

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Set up an interrupt monitor and bind it to the workbook
                InterruptMonitor monitor = new InterruptMonitor();
                workbook.InterruptMonitor = monitor;

                // Register the cancellation token so that when it is cancelled,
                // the monitor's Interrupt method is called.
                cts.Token.Register(() => monitor.Interrupt());

                // Configure TIFF rendering options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                    // Optional: set color depth if needed
                    // TiffColorDepth = ColorDepth.Format24bpp
                };

                // Render the first worksheet to TIFF
                SheetRender renderer = new SheetRender(workbook.Worksheets[0], options);

                Console.WriteLine("Starting TIFF conversion...");

                // The ToTiff method will periodically check the interrupt monitor.
                renderer.ToTiff(outputPath);

                Console.WriteLine($"TIFF conversion completed successfully. File saved to \"{outputPath}\".");
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                Console.WriteLine("TIFF conversion was interrupted by the user.");
                // Clean up partially written file if it exists
                if (File.Exists(outputPath))
                {
                    try
                    {
                        File.Delete(outputPath);
                        Console.WriteLine("Partial output file deleted.");
                    }
                    catch (Exception deleteEx)
                    {
                        Console.WriteLine($"Failed to delete partial file: {deleteEx.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
