using System;
using Aspose.Cells;

namespace ThreadedCommentDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "ThreadedComment_J12.xlsx";

            // Create a new workbook (you can also load an existing file if needed)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Create threaded comment authors
            // ------------------------------------------------------------
            // Parameters: name, userId (e‑mail), providerId (any string you like)
            int author1Id = workbook.Worksheets.ThreadedCommentAuthors.Add("Alice", "alice@example.com", "A1");
            int author2Id = workbook.Worksheets.ThreadedCommentAuthors.Add("Bob", "bob@example.com", "B1");

            ThreadedCommentAuthor authorAlice = workbook.Worksheets.ThreadedCommentAuthors[author1Id];
            ThreadedCommentAuthor authorBob   = workbook.Worksheets.ThreadedCommentAuthors[author2Id];

            // ------------------------------------------------------------
            // 2. Add a regular comment to cell J12 (required as a container for threaded comments)
            // ------------------------------------------------------------
            int commentIndex = worksheet.Comments.Add("J12");
            Comment comment = worksheet.Comments[commentIndex];

            // Optional: set a note for the base comment (visible when threaded view is off)
            comment.Note = "Base comment for J12";

            // ------------------------------------------------------------
            // 3. Add the first threaded comment (the thread starter)
            // ------------------------------------------------------------
            int threadStartIndex = comment.ThreadedComments.Add("Initial threaded comment from Alice.", authorAlice);
            ThreadedComment threadStart = comment.ThreadedComments[threadStartIndex];

            // Set additional properties if desired
            threadStart.CreatedTime = DateTime.Now;
            threadStart.Notes = "This is the first note in the thread.";

            // ------------------------------------------------------------
            // 4. Add a reply to the threaded comment (Bob replies)
            // ------------------------------------------------------------
            int replyIndex = comment.ThreadedComments.Add("Reply from Bob: Thanks for the info!", authorBob);
            ThreadedComment reply = comment.ThreadedComments[replyIndex];

            // You can also modify the reply after creation
            reply.CreatedTime = DateTime.Now;
            reply.Notes = "Additional notes attached to Bob's reply.";

            // ------------------------------------------------------------
            // 5. Save the workbook
            // ------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Threaded comment hierarchy in cell J12:");
                Console.WriteLine($"- Thread starter (Alice): {threadStart.Notes}");
                Console.WriteLine($"- Reply (Bob): {reply.Notes}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}