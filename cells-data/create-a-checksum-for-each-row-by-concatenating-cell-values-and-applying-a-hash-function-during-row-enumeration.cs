using Aspose.Cells;
using System;
using System.Text;
using System.Security.Cryptography;

class Program
{
    static void Main()
    {
        // Load the workbook (replace with your actual file path)
        Workbook workbook = new Workbook("input.xlsx");

        // Work with the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Determine the range of data
        int maxRow = cells.MaxDataRow;       // zero‑based index of the last row with data
        int maxCol = cells.MaxDataColumn;    // zero‑based index of the last column with data

        // Iterate through each row
        for (int row = 0; row <= maxRow; row++)
        {
            // Concatenate all cell values in the current row
            StringBuilder concatenated = new StringBuilder();
            for (int col = 0; col <= maxCol; col++)
            {
                // Use StringValue to get the cell content as text
                concatenated.Append(cells[row, col].StringValue);
            }

            // Compute a SHA‑256 hash of the concatenated string
            string checksum = ComputeSha256Hash(concatenated.ToString());

            // Write the checksum to the column right after the existing data
            cells[row, maxCol + 1].PutValue(checksum);
        }

        // Save the modified workbook (replace with your desired output path)
        workbook.Save("output.xlsx");
    }

    // Helper method to compute SHA‑256 hash and return it as a hex string
    private static string ComputeSha256Hash(string rawData)
    {
        using (SHA256 sha256 = SHA256.Create())
        {
            byte[] bytes = Encoding.UTF8.GetBytes(rawData);
            byte[] hashBytes = sha256.ComputeHash(bytes);

            StringBuilder builder = new StringBuilder(hashBytes.Length * 2);
            foreach (byte b in hashBytes)
                builder.Append(b.ToString("x2")); // format as two‑digit hex

            return builder.ToString();
        }
    }
}