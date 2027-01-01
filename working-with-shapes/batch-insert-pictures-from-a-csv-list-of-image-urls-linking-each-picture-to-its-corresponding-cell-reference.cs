using System;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing; // Required for Picture and PlacementType

namespace BatchInsertPicturesFromCsv
{
    class Program
    {
        // Entry point
        static async Task Main(string[] args)
        {
            // Path to the CSV file. Each line must be: CellReference,ImageUrl
            // Example: A1,https://example.com/image1.png
            const string csvPath = "images.csv";

            if (!File.Exists(csvPath))
            {
                Console.Error.WriteLine($"Error: CSV file not found at path '{csvPath}'.");
                return;
            }

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Prepare HttpClient for downloading images
            using HttpClient httpClient = new HttpClient();

            // Process each line in the CSV
            string[] lines;
            try
            {
                lines = await File.ReadAllLinesAsync(csvPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: Unable to read CSV file. Exception: {ex.Message}");
                return;
            }

            int lineNumber = 0;
            foreach (string rawLine in lines)
            {
                lineNumber++;
                // Skip empty lines
                if (string.IsNullOrWhiteSpace(rawLine))
                    continue;

                // Split by first comma only (in case URL contains commas)
                int commaIndex = rawLine.IndexOf(',');
                if (commaIndex <= 0 || commaIndex == rawLine.Length - 1)
                {
                    Console.Error.WriteLine($"Warning: Line {lineNumber} is malformed and will be skipped. Content: '{rawLine}'");
                    continue;
                }

                string cellRef = rawLine.Substring(0, commaIndex).Trim();
                string imageUrl = rawLine.Substring(commaIndex + 1).Trim();

                if (string.IsNullOrEmpty(cellRef) || string.IsNullOrEmpty(imageUrl))
                {
                    Console.Error.WriteLine($"Warning: Line {lineNumber} missing cell reference or URL. Skipping.");
                    continue;
                }

                // Validate cell reference
                if (!CellReferenceIsValid(cellRef))
                {
                    Console.Error.WriteLine($"Warning: Line {lineNumber} contains invalid cell reference '{cellRef}'. Skipping.");
                    continue;
                }

                // Download image
                byte[] imageBytes;
                try
                {
                    Console.WriteLine($"Downloading image from '{imageUrl}' (Line {lineNumber})...");
                    imageBytes = await httpClient.GetByteArrayAsync(imageUrl);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error: Failed to download image from '{imageUrl}' on line {lineNumber}. Exception: {ex.Message}");
                    continue;
                }

                // Write image to a temporary file because Pictures.Add expects a file path
                string tempImagePath = Path.GetTempFileName();
                try
                {
                    await File.WriteAllBytesAsync(tempImagePath, imageBytes);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error: Unable to write temporary image file for line {lineNumber}. Exception: {ex.Message}");
                    continue;
                }

                // Determine row and column indices from the cell reference
                int rowIndex = worksheet.Cells[cellRef].Row;
                int columnIndex = worksheet.Cells[cellRef].Column;

                // Insert picture
                int pictureIndex;
                try
                {
                    pictureIndex = worksheet.Pictures.Add(rowIndex, columnIndex, tempImagePath);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error: Failed to add picture to cell '{cellRef}' on line {lineNumber}. Exception: {ex.Message}");
                    File.Delete(tempImagePath);
                    continue;
                }

                // Retrieve the picture object (optional: you can adjust its properties here)
                Picture picture = worksheet.Pictures[pictureIndex];
                picture.Placement = PlacementType.FreeFloating; // Ensure picture floats over cells

                // Add a hyperlink to the cell that contains the picture
                // HyperlinkCollection.Add(string firstRow, int firstColumn, int totalRows, int totalColumns, string url)
                try
                {
                    worksheet.Hyperlinks.Add(cellRef, 1, 1, imageUrl);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Warning: Unable to add hyperlink to cell '{cellRef}' on line {lineNumber}. Exception: {ex.Message}");
                    // Not fatal – continue processing other rows
                }

                // Clean up temporary image file
                try
                {
                    File.Delete(tempImagePath);
                }
                catch
                {
                    // If deletion fails, ignore – OS will clean up temp files eventually
                }

                Console.WriteLine($"Successfully inserted picture into '{cellRef}' and linked to URL.");
            }

            // Save the workbook
            const string outputPath = "output.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: Failed to save workbook. Exception: {ex.Message}");
            }
        }

        // Simple validation for cell references (e.g., A1, B12, AA100)
        private static bool CellReferenceIsValid(string reference)
        {
            if (string.IsNullOrWhiteSpace(reference))
                return false;

            // Use Aspose.Cells utility to try parsing; if it throws, it's invalid
            try
            {
                // This will throw if the reference is not valid
                CellNameToIndex(reference);
                return true;
            }
            catch
            {
                return false;
            }
        }

        // Helper that uses Aspose.Cells internal parsing to get row/column indices
        private static (int row, int column) CellNameToIndex(string cellName)
        {
            // Create a temporary workbook for the conversion.
            Workbook tempWb = new Workbook();
            Worksheet tempWs = tempWb.Worksheets[0];
            Cell cell = tempWs.Cells[cellName];
            return (cell.Row, cell.Column);
        }
    }
}