using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExamples
{
    /// <summary>
    /// Demonstrates opening an encrypted workbook without providing a password.
    /// The expected behavior is that a CellsException is thrown indicating that a password is required.
    /// </summary>
    public class EncryptedWorkbookDemo
    {
        public static void Main()
        {
            try
            {
                // Create a simple workbook and put a value in a cell
                var workbook = new Workbook();
                workbook.Worksheets[0].Cells["A1"].PutValue("Sample");

                // Encrypt the workbook with a password
                workbook.Settings.Password = "MySecretPassword";

                // Save the encrypted workbook to a memory stream
                using (var stream = new MemoryStream())
                {
                    workbook.Save(stream, SaveFormat.Xlsx);
                    stream.Position = 0; // Reset stream position for reading

                    // Attempt to load the encrypted workbook without providing a password
                    // Expect a CellsException indicating that a password is required
                    try
                    {
                        var loadedWorkbook = new Workbook(stream);
                        // If no exception is thrown, the test has failed
                        Console.WriteLine("Test Failed: No exception was thrown when opening an encrypted workbook without a password.");
                    }
                    catch (CellsException ex)
                    {
                        // Verify that the exception message mentions password protection
                        if (ex.Message != null && ex.Message.IndexOf("Password", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            Console.WriteLine("Test Passed: Caught expected CellsException - " + ex.Message);
                        }
                        else
                        {
                            Console.WriteLine("Test Failed: Caught CellsException, but message does not mention password. Message: " + ex.Message);
                        }
                    }
                }
            }
            catch (Exception unexpectedEx)
            {
                // Catch any unexpected exceptions to prevent the application from crashing
                Console.WriteLine("An unexpected error occurred: " + unexpectedEx.Message);
            }
        }
    }
}