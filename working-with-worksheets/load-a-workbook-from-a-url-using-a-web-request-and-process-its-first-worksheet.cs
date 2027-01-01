using System;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;
using Aspose.Cells;

namespace LoadWorkbookFromUrl
{
    class Program
    {
        // Entry point - async to allow awaiting HttpClient calls
        static async Task Main(string[] args)
        {
            // URL of the workbook to download. Can be passed as a command‑line argument.
            string workbookUrl = args.Length > 0
                ? args[0]
                : "https://github.com/aspose-cells/Aspose.Cells-for-.NET/raw/master/Examples/Data/Book1.xlsx";

            // Optional: local file name to save the downloaded workbook for inspection.
            string localFilePath = "downloaded_workbook.xlsx";

            try
            {
                // Download the workbook into a memory stream.
                using (HttpClient httpClient = new HttpClient())
                using (HttpResponseMessage response = await httpClient.GetAsync(workbookUrl))
                {
                    response.EnsureSuccessStatusCode();

                    // Read the content as a stream.
                    using (Stream contentStream = await response.Content.ReadAsStreamAsync())
                    {
                        // Optionally copy to a file so you can open it later.
                        using (FileStream fileStream = new FileStream(localFilePath, FileMode.Create, FileAccess.Write, FileShare.None))
                        {
                            await contentStream.CopyToAsync(fileStream);
                        }

                        // Reset the stream position to the beginning for Aspose.Cells.
                        contentStream.Position = 0;

                        // Load the workbook from the stream.
                        Workbook workbook = new Workbook(contentStream);

                        // Process the first worksheet.
                        if (workbook.Worksheets.Count == 0)
                        {
                            Console.WriteLine("The workbook does not contain any worksheets.");
                            return;
                        }

                        Worksheet firstSheet = workbook.Worksheets[0];
                        Cells cells = firstSheet.Cells;

                        Console.WriteLine($"Processing worksheet: \"{firstSheet.Name}\"");
                        Console.WriteLine("First 5 rows (A to D columns):");

                        // Print values from the first 5 rows and first 4 columns (A‑D).
                        for (int row = 0; row < 5; row++)
                        {
                            string rowValues = "";
                            for (int col = 0; col < 4; col++)
                            {
                                // Use .StringValue to get a readable representation.
                                string cellValue = cells[row, col].StringValue;
                                rowValues += $"{cellValue}\t";
                            }
                            Console.WriteLine(rowValues.TrimEnd('\t'));
                        }

                        // Example of a simple calculation: count non‑empty cells in column A.
                        int nonEmptyCount = 0;
                        for (int row = 0; row < cells.MaxDataRow + 1; row++)
                        {
                            if (!string.IsNullOrWhiteSpace(cells[row, 0].StringValue))
                                nonEmptyCount++;
                        }
                        Console.WriteLine($"Non‑empty cells in column A: {nonEmptyCount}");

                        // Save the workbook to a new file after processing (optional).
                        string outputPath = "processed_workbook.xlsx";
                        workbook.Save(outputPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Workbook saved to \"{outputPath}\"");
                    }
                }
            }
            catch (HttpRequestException httpEx)
            {
                Console.Error.WriteLine($"Error downloading workbook from URL \"{workbookUrl}\": {httpEx.Message}");
            }
            catch (IOException ioEx)
            {
                Console.Error.WriteLine($"IO error while handling the workbook file: {ioEx.Message}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}