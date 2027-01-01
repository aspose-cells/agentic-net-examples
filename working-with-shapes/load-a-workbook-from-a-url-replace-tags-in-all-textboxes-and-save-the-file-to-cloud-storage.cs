using System;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextBoxTagReplacer
{
    class Program
    {
        // Entry point
        static async Task Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 4)
            {
                Console.WriteLine("Usage: AsposeCellsTextBoxTagReplacer <WorkbookUrlOrPath> <TagToReplace> <ReplacementText> <OutputDirectory> [BlobName]");
                Console.WriteLine("Example: AsposeCellsTextBoxTagReplacer https://example.com/template.xlsx {{Name}} JohnDoe C:\\Outputs");
                return;
            }

            string workbookSource = args[0];
            string tagToReplace = args[1];
            string replacementText = args[2];
            string outputDirectory = args[3];
            string blobName = args.Length >= 5 ? args[4] : $"processed_{DateTime.UtcNow:yyyyMMdd_HHmmss}.xlsx";

            try
            {
                // 1. Load the workbook (from URL or local file)
                Workbook workbook;
                if (File.Exists(workbookSource))
                {
                    Console.WriteLine($"Loading workbook from local file: {workbookSource}");
                    workbook = new Workbook(workbookSource);
                }
                else
                {
                    Console.WriteLine($"Downloading workbook from: {workbookSource}");
                    byte[] workbookBytes = await DownloadFileAsync(workbookSource);
                    using var workbookStream = new MemoryStream(workbookBytes);
                    Console.WriteLine("Loading workbook into Aspose.Cells");
                    workbook = new Workbook(workbookStream);
                }

                // 2. Replace tags in all TextBoxes across all worksheets
                Console.WriteLine($"Replacing tag '{tagToReplace}' with '{replacementText}' in all TextBoxes");
                ReplaceTagsInAllTextBoxes(workbook, tagToReplace, replacementText);

                // 3. Save the modified workbook into a memory stream
                Console.WriteLine("Saving modified workbook to memory");
                using var outputStream = new MemoryStream();
                workbook.Save(outputStream, SaveFormat.Xlsx);
                outputStream.Position = 0; // Reset stream position for saving

                // 4. Save the result to a local file (or to Azure Blob if desired)
                string targetPath = Path.Combine(outputDirectory, blobName);
                Console.WriteLine($"Saving result to local file: {targetPath}");
                await SaveToFileAsync(outputStream, targetPath);

                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        // Downloads a file from a given URL and returns its bytes
        private static async Task<byte[]> DownloadFileAsync(string url)
        {
            try
            {
                using var httpClient = new HttpClient();
                HttpResponseMessage response = await httpClient.GetAsync(url);
                response.EnsureSuccessStatusCode();
                return await response.Content.ReadAsByteArrayAsync();
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to download file from '{url}': {ex.Message}");
                throw;
            }
        }

        // Iterates through all worksheets and their TextBoxes, performing tag replacement
        private static void ReplaceTagsInAllTextBoxes(Workbook workbook, string tag, string replacement)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                TextBoxCollection textBoxes = sheet.TextBoxes;
                for (int i = 0; i < textBoxes.Count; i++)
                {
                    TextBox tb = textBoxes[i];
                    if (!string.IsNullOrEmpty(tb.Text) && tb.Text.Contains(tag))
                    {
                        string original = tb.Text;
                        tb.Text = original.Replace(tag, replacement);
                        Console.WriteLine($"Worksheet '{sheet.Name}' TextBox #{i} updated.");
                    }
                }
            }
        }

        // Saves a stream to a local file, ensuring the directory exists
        private static async Task SaveToFileAsync(Stream dataStream, string filePath)
        {
            try
            {
                string directory = Path.GetDirectoryName(filePath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                using var fileStream = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None);
                dataStream.Position = 0;
                await dataStream.CopyToAsync(fileStream);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to save file '{filePath}': {ex.Message}");
                throw;
            }
        }
    }
}