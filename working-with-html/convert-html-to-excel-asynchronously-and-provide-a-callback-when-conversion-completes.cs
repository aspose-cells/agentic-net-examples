// Title: Convert HTML to XLSX asynchronously with Aspose.Cells and receive a success/failure callback (C#)
// Common Searches: aspnet convert html file to xlsx asynchronously using Aspose.Cells | c# Aspose.Cells HtmlLoadOptions async conversion with callback | how to run Aspose.Cells HTML to Excel conversion on a background thread | await ConvertHtmlToExcelAsync Aspose.Cells example | c# get notification after Aspose.Cells HTML to Excel conversion completes
// Tags: asynchronous HTML to XLSX conversion Aspose.Cells | HtmlLoadOptions workbook import | C# callback Action<bool, Exception> | Task.Run background conversion Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

namespace HtmlToExcelAsyncDemo
{
    // Demonstrates an async method that validates file paths, loads an HTML file into an Aspose.Cells Workbook using HtmlLoadOptions on a background thread, saves it as an XLSX file, and invokes a provided Action<bool, Exception?> callback to signal success or failure; the Main method shows how to call the method and wait for the callback using a TaskCompletionSource.
    class Program
    {
        /// <param name="htmlFilePath">Full path to the source HTML file.</param>
        /// <param name="excelFilePath">Full path where the resulting Excel file will be saved.</param>
        /// <param name="callback">
        /// Callback invoked when the conversion finishes.
        /// The first argument is true if conversion succeeded, false otherwise.
        /// The second argument contains the exception if one occurred (null on success).
        /// </param>
        /// <returns>A Task representing the asynchronous operation.</returns>
        static async Task ConvertHtmlToExcelAsync(string htmlFilePath, string excelFilePath, Action<bool, Exception?> callback)
        {
            // Validate input parameters early.
            if (string.IsNullOrWhiteSpace(htmlFilePath))
                throw new ArgumentException("HTML file path must be provided.", nameof(htmlFilePath));

            if (string.IsNullOrWhiteSpace(excelFilePath))
                throw new ArgumentException("Excel file path must be provided.", nameof(excelFilePath));

            if (!File.Exists(htmlFilePath))
                throw new FileNotFoundException("The specified HTML file does not exist.", htmlFilePath);

            try
            {
                // Run the potentially CPU‑bound conversion on a background thread.
                await Task.Run(() =>
                {
                    // Load the HTML file into a Workbook. HtmlLoadOptions can be used to fine‑tune the import.
                    var loadOptions = new HtmlLoadOptions(); // No LoadAllWorksheets property in this version.

                    // Create the workbook from the HTML source.
                    var workbook = new Workbook(htmlFilePath, loadOptions);

                    // Ensure the output directory exists.
                    var outputDir = Path.GetDirectoryName(excelFilePath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Save the workbook in XLSX format.
                    workbook.Save(excelFilePath, SaveFormat.Xlsx);
                });

                // If we reach here, conversion succeeded.
                callback?.Invoke(true, null);
            }
            catch (Exception ex)
            {
                // Propagate the error via the callback.
                callback?.Invoke(false, ex);
            }
        }

        static async Task Main(string[] args)
        {
            // Example input and output paths. Adjust as needed.
            string htmlInputPath = Path.Combine(Directory.GetCurrentDirectory(), "sample.html");
            string excelOutputPath = Path.Combine(Directory.GetCurrentDirectory(), "result.xlsx");

            // Ensure the sample HTML file exists for the demo.
            if (!File.Exists(htmlInputPath))
            {
                Console.WriteLine($"HTML source file not found at: {htmlInputPath}");
                Console.WriteLine("Create a simple HTML file named 'sample.html' in the executable directory and rerun the program.");
                return;
            }

            // Use a TaskCompletionSource to wait for the callback before exiting Main.
            var conversionFinished = new TaskCompletionSource<bool>();

            // Start the asynchronous conversion.
            await ConvertHtmlToExcelAsync(
                htmlInputPath,
                excelOutputPath,
                (success, exception) =>
                {
                    if (success)
                    {
                        Console.WriteLine($"HTML successfully converted to Excel. File saved at: {excelOutputPath}");
                    }
                    else
                    {
                        Console.WriteLine($"Conversion failed: {exception?.Message}");
                    }

                    // Signal Main that the operation has completed.
                    conversionFinished.SetResult(success);
                });

            // Await the signal from the callback to keep the console alive until conversion ends.
            await conversionFinished.Task;
        }
    }
}
