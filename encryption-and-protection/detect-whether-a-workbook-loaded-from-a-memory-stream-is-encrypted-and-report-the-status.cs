using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main()
        {
            try
            {
                // Obtain a memory stream that contains workbook data.
                using (MemoryStream memoryStream = GetWorkbookMemoryStream())
                {
                    // Load the workbook from the memory stream with default load options.
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                    Workbook workbook = new Workbook(memoryStream, loadOptions);

                    // Determine whether the workbook is encrypted.
                    bool isEncrypted = workbook.Settings.IsEncrypted;

                    // Report the encryption status.
                    Console.WriteLine(isEncrypted
                        ? "The workbook loaded from the memory stream is encrypted."
                        : "The workbook loaded from the memory stream is not encrypted.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Returns a MemoryStream containing workbook data.
        /// If a sample file exists, it is loaded; otherwise, a new empty workbook is created.
        /// </summary>
        private static MemoryStream GetWorkbookMemoryStream()
        {
            const string samplePath = "sample.xlsx";

            // If the sample file exists, read it into a memory stream.
            if (File.Exists(samplePath))
            {
                byte[] fileBytes = File.ReadAllBytes(samplePath);
                return new MemoryStream(fileBytes);
            }

            // If the file does not exist, create a new workbook and return its stream.
            Workbook wb = new Workbook();
            MemoryStream ms = new MemoryStream();
            wb.Save(ms, SaveFormat.Xlsx);
            ms.Position = 0; // Reset position for reading.
            return ms;
        }
    }
}