using System;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;

namespace AsposeCellsMemoryStreamDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Expects one or more file paths to existing Excel workbooks as command‑line arguments.
        /// The workbooks are merged into a single workbook which is then saved into a MemoryStream
        /// and posted to a web API endpoint.
        /// </summary>
        static async Task Main(string[] args)
        {
            // Validate input arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsMemoryStreamDemo <path-to-workbook-1> [<path-to-workbook-2> ...]");
                return;
            }

            // Verify that each supplied file exists before proceeding
            foreach (var path in args)
            {
                if (!File.Exists(path))
                {
                    Console.WriteLine($"Error: File not found – \"{path}\"");
                    return;
                }
            }

            try
            {
                // Merge the supplied workbooks into a single workbook
                Workbook mergedWorkbook = MergeWorkbooks(args);

                // Save the merged workbook into a MemoryStream (XLSX format)
                using (MemoryStream memoryStream = new MemoryStream())
                {
                    mergedWorkbook.Save(memoryStream, SaveFormat.Xlsx);
                    Console.WriteLine($"Merged workbook saved to memory stream. Size = {memoryStream.Length} bytes.");

                    // Reset stream position before reading/sending
                    memoryStream.Position = 0;

                    // Transmit the stream via a web API (example endpoint)
                    string apiUrl = "https://example.com/api/upload"; // Replace with real endpoint
                    HttpResponseMessage response = await PostWorkbookAsync(memoryStream, apiUrl, "merged.xlsx");

                    if (response.IsSuccessStatusCode)
                    {
                        Console.WriteLine($"Upload succeeded. Server responded with status code {response.StatusCode}.");
                    }
                    else
                    {
                        Console.WriteLine($"Upload failed. Status code: {response.StatusCode}. Reason: {response.ReasonPhrase}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Merges multiple workbooks into a single workbook.
        /// Each source workbook's worksheets are copied into the destination workbook.
        /// </summary>
        /// <param name="workbookPaths">Array of full file paths to source workbooks.</param>
        /// <returns>A new Workbook instance containing all copied worksheets.</returns>
        private static Workbook MergeWorkbooks(string[] workbookPaths)
        {
            // Create an empty workbook that will hold the merged content
            Workbook destination = new Workbook();

            // Remove the default empty worksheet that Aspose.Cells creates by default
            destination.Worksheets.Clear();

            foreach (var path in workbookPaths)
            {
                try
                {
                    // Load the source workbook
                    Workbook source = new Workbook(path);

                    // Iterate through each worksheet in the source workbook
                    foreach (Worksheet srcSheet in source.Worksheets)
                    {
                        // Add a copy of the source worksheet to the destination workbook
                        int newIndex = destination.Worksheets.AddCopy(srcSheet.Name);

                        // Ensure the copied sheet name is unique within the destination workbook
                        string baseName = srcSheet.Name;
                        string newName = baseName;
                        int suffix = 1;
                        while (destination.Worksheets.Any(ws => ws.Name.Equals(newName, StringComparison.OrdinalIgnoreCase)))
                        {
                            newName = $"{baseName}_{suffix++}";
                        }

                        destination.Worksheets[newIndex].Name = newName;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process workbook \"{path}\": {ex.Message}");
                }
            }

            // Ensure at least one worksheet exists (Aspose.Cells requires it)
            if (destination.Worksheets.Count == 0)
            {
                destination.Worksheets.Add("Sheet1");
            }

            return destination;
        }

        /// <summary>
        /// Posts the workbook content stored in a MemoryStream to a specified HTTP endpoint.
        /// </summary>
        /// <param name="stream">MemoryStream containing the workbook data.</param>
        /// <param name="url">Target API URL.</param>
        /// <param name="fileName">File name to use in the multipart/form‑data content.</param>
        /// <returns>HttpResponseMessage returned by the server.</returns>
        private static async Task<HttpResponseMessage> PostWorkbookAsync(MemoryStream stream, string url, string fileName)
        {
            using (HttpClient client = new HttpClient())
            using (var content = new MultipartFormDataContent())
            using (var streamContent = new StreamContent(stream))
            {
                streamContent.Headers.ContentType = new MediaTypeHeaderValue(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
                content.Add(streamContent, "file", fileName);

                // Add any additional headers required by the API here
                // e.g., client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", "your-token");

                HttpResponseMessage response = await client.PostAsync(url, content);
                return response;
            }
        }
    }
}