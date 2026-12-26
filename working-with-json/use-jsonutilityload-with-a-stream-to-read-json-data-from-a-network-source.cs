using System;
using System.IO;
using System.Net.Http;
using System.Reflection;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace AsposeCellsJsonLoadDemo
{
    class Program
    {
        // Entry point – async to allow awaiting network calls
        static async Task Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Please provide the JSON URL as the first argument.");
                return;
            }

            string jsonUrl = args[0];
            Console.WriteLine($"Downloading JSON data from: {jsonUrl}");

            // Create HttpClient (dispose automatically at the end of the method)
            using (HttpClient httpClient = new HttpClient())
            {
                try
                {
                    // Get the response stream
                    using (HttpResponseMessage response = await httpClient.GetAsync(jsonUrl, HttpCompletionOption.ResponseHeadersRead))
                    {
                        response.EnsureSuccessStatusCode();

                        using (Stream jsonStream = await response.Content.ReadAsStreamAsync())
                        {
                            // Try to locate a static Load(Stream) method on JsonUtility via reflection
                            MethodInfo loadMethod = typeof(JsonUtility).GetMethod(
                                "Load",
                                BindingFlags.Public | BindingFlags.Static,
                                null,
                                new Type[] { typeof(Stream) },
                                null);

                            if (loadMethod != null)
                            {
                                // The method exists – invoke it directly
                                Console.WriteLine("Found JsonUtility.Load(Stream) method. Invoking...");

                                // The return type is unknown; capture it as object
                                object loadResult = loadMethod.Invoke(null, new object[] { jsonStream });

                                // If the method returns a Workbook, we can work with it
                                if (loadResult is Workbook workbookFromLoad)
                                {
                                    Console.WriteLine("JSON loaded into Workbook via JsonUtility.Load.");
                                    SaveWorkbook(workbookFromLoad);
                                }
                                else
                                {
                                    Console.WriteLine($"JsonUtility.Load returned an object of type: {loadResult?.GetType().FullName ?? "null"}");
                                    // If the result is not a Workbook, we simply acknowledge the call.
                                }
                            }
                            else
                            {
                                // No Load(Stream) – fall back to reading the stream into a string
                                Console.WriteLine("JsonUtility.Load(Stream) not found. Falling back to ImportData(string, ...)");

                                // Reset stream position if possible
                                if (jsonStream.CanSeek)
                                    jsonStream.Seek(0, SeekOrigin.Begin);

                                using (StreamReader reader = new StreamReader(jsonStream))
                                {
                                    string jsonContent = await reader.ReadToEndAsync();

                                    // Prepare a new workbook to import the JSON data into
                                    Workbook workbook = new Workbook();

                                    // Use ImportData – this method is documented in the SDK
                                    // Parameters: json string, target Cells collection, start row, start column, layout options
                                    JsonLayoutOptions layoutOptions = new JsonLayoutOptions(); // default options
                                    JsonUtility.ImportData(jsonContent, workbook.Worksheets[0].Cells, 0, 0, layoutOptions);

                                    Console.WriteLine("JSON imported into workbook using JsonUtility.ImportData.");
                                    SaveWorkbook(workbook);
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"An error occurred while processing the JSON data: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// Saves the provided workbook to a file named "Output.xlsx" in the current directory.
        /// </summary>
        /// <param name="workbook">The workbook to save.</param>
        private static void SaveWorkbook(Workbook workbook)
        {
            const string outputFileName = "Output.xlsx";

            try
            {
                workbook.Save(outputFileName, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputFileName)}'.");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
            }
        }
    }
}