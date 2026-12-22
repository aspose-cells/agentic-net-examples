using System;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Retrieve the worksheet password from an environment variable.
            // Ensure the environment variable "WORKSHEET_PASSWORD" is set securely.
            string password = Environment.GetEnvironmentVariable("WORKSHEET_PASSWORD");

            // Load the workbook from a file. Replace "input.xlsx" with the actual file path.
            Workbook workbook = new Workbook("input.xlsx");

            // Access the worksheet you want to unprotect.
            // Here we use the first worksheet (index 0). Change the index or use the name as needed.
            Worksheet worksheet = workbook.Worksheets[0];

            // Unprotect the worksheet using the retrieved password.
            // If the password is null or empty, the method will throw an exception.
            worksheet.Unprotect(password);

            // Save the modified workbook to a new file.
            // Replace "output.xlsx" with the desired output path.
            workbook.Save("output.xlsx");
        }
    }
}