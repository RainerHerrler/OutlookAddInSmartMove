using System;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SmartMove.OutlookAddIn
{
    internal sealed class OutlookMarkdownExporter
    {
        private const int MaxOutlookPathLength = 259;
        private static readonly Regex InvalidNameCharacters = new Regex(@"[<>:""/\\|?*\x00-\x1F]");
        private static readonly Regex DeviceName = new Regex(
            @"^(?:CON|PRN|AUX|NUL|(?:COM|LPT)[0-9¹²³]) *(?:\.|$)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex MarkdownPunctuation = new Regex(@"[\\\x60*_{}\[\]()<>#!|~&]");

        public OutlookMarkdownExporter(string destination, string folderName)
        {
            Destination = CreateDirectory(Path.GetFullPath(destination), folderName);
        }

        public string Destination { get; }
        public long ExportedEmails { get; private set; }
        public long Errors { get; private set; }
        public string FirstError { get; private set; }

        public void Export(Outlook.MAPIFolder folder)
        {
            ExportFolder(folder, Destination);
        }

        private void ExportFolder(Outlook.MAPIFolder folder, string directory)
        {
            TryExport("read folder items", () => ExportItems(folder, directory));
            TryExport("read subfolders", () => ExportSubfolders(folder, directory));
        }

        private void ExportItems(Outlook.MAPIFolder folder, string directory)
        {
            Outlook.Items items = null;
            try
            {
                items = folder.Items;
                int count = items.Count;
                for (int index = 1; index <= count; index++)
                {
                    TryExport("export mail", () =>
                    {
                        object item = null;
                        try
                        {
                            item = items[index];
                            if (item is Outlook.MailItem mail)
                            {
                                ExportMail(mail, directory);
                                ExportedEmails++;
                            }
                        }
                        finally
                        {
                            SmartMoveAddIn.ReleaseCom(item);
                        }
                    });
                }
            }
            finally
            {
                SmartMoveAddIn.ReleaseCom(items);
            }
        }

        private void ExportSubfolders(Outlook.MAPIFolder folder, string directory)
        {
            Outlook.Folders subfolders = null;
            try
            {
                subfolders = folder.Folders;
                int count = subfolders.Count;
                for (int index = 1; index <= count; index++)
                {
                    TryExport("export subfolder", () =>
                    {
                        Outlook.MAPIFolder subfolder = null;
                        try
                        {
                            subfolder = subfolders[index];
                            string subdirectory = CreateDirectory(directory, subfolder.Name);
                            ExportFolder(subfolder, subdirectory);
                        }
                        finally
                        {
                            SmartMoveAddIn.ReleaseCom(subfolder);
                        }
                    });
                }
            }
            finally
            {
                SmartMoveAddIn.ReleaseCom(subfolders);
            }
        }

        private void ExportMail(Outlook.MailItem mail, string directory)
        {
            DateTime timestamp = GetTimestamp(mail);
            string sender = mail.SenderName;
            if (string.IsNullOrWhiteSpace(sender))
            {
                sender = AddressHeuristic.GetSenderAddress(mail);
            }

            sender = TextOrFallback(sender, "Unbekannter Absender");
            string subject = TextOrFallback(mail.Subject, "Ohne Betreff");
            string body = mail.Body ?? string.Empty;
            string timestampName = timestamp.ToString("yyyy-MM-dd-HH-mm-ss", CultureInfo.InvariantCulture);
            Outlook.Attachments attachments = null;
            try
            {
                attachments = mail.Attachments;
                int attachmentCount = attachments.Count;
                int stemLimit = GetNameLimit(directory) - (attachmentCount > 0 ? 25 : 3);
                int textLimit = stemLimit - timestampName.Length - 2;
                if (textLimit < 2)
                {
                    throw new PathTooLongException("Der Zielpfad ist zu lang für den E-Mail-Dateinamen.");
                }

                string subjectName = CleanName(subject);
                int senderLimit = Math.Max(textLimit / 2, textLimit - subjectName.Length);
                string name = timestampName + "-" + Shorten(CleanName(sender), senderLimit) + "-" + subjectName;
                string path = FindAvailablePath(directory, name, ".md", stemLimit);
                string prefix = Path.GetFileNameWithoutExtension(path) + "-";
                using (var file = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                using (var writer = new StreamWriter(file, new UTF8Encoding(false)))
                {
                    writer.WriteLine("# " + EscapeMarkdown(subject));
                    writer.WriteLine();
                    writer.WriteLine("- **Absender:** " + EscapeMarkdown(sender));
                    writer.WriteLine("- **Datum:** " + timestamp.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture));
                    writer.WriteLine();
                    WriteBody(writer, body);
                    if (attachmentCount > 0)
                    {
                        writer.WriteLine();
                        writer.WriteLine("## Anhänge");
                        writer.WriteLine();
                        for (int index = 1; index <= attachmentCount; index++)
                        {
                            TryExport("export attachment", () => ExportAttachment(attachments, index, directory, prefix, writer));
                        }
                    }
                }
            }
            finally
            {
                SmartMoveAddIn.ReleaseCom(attachments);
            }
        }

        private static void ExportAttachment(Outlook.Attachments attachments, int index, string directory, string prefix, TextWriter writer)
        {
            Outlook.Attachment attachment = null;
            try
            {
                attachment = attachments[index];
                string label = TextOrFallback(attachment.FileName, "Anhang");
                string name = CleanName(label);
                string extension = Path.GetExtension(name);
                int nameLimit = GetNameLimit(directory) - prefix.Length;
                if (extension.Length > nameLimit / 2)
                {
                    extension = Shorten(extension, nameLimit / 2).TrimEnd('.');
                }

                string path = FindAvailablePath(
                    directory, Path.GetFileNameWithoutExtension(name), extension, nameLimit - extension.Length, prefix);
                try
                {
                    attachment.SaveAsFile(path);
                }
                catch (COMException)
                {
                    File.Delete(path);
                    throw;
                }

                writer.WriteLine("- [" + EscapeMarkdown(label) + "](./" + Uri.EscapeDataString(Path.GetFileName(path)) + ")");
            }
            finally
            {
                SmartMoveAddIn.ReleaseCom(attachment);
            }
        }

        private static DateTime GetTimestamp(Outlook.MailItem mail)
        {
            DateTime sent = mail.SentOn;
            if (sent.Year != 4501)
            {
                return sent;
            }

            DateTime received = mail.ReceivedTime;
            return received.Year != 4501 ? received : mail.CreationTime;
        }

        private static void WriteBody(TextWriter writer, string body)
        {
            // Choose a fence the original message cannot close.
            int fenceLength = 3;
            foreach (Match match in Regex.Matches(body, "~+"))
            {
                fenceLength = Math.Max(fenceLength, match.Length + 1);
            }

            string fence = new string('~', fenceLength);
            writer.WriteLine(fence);
            writer.WriteLine(body);
            writer.WriteLine(fence);
        }

        private static string EscapeMarkdown(string text)
        {
            return MarkdownPunctuation.Replace(text.Replace('\r', ' ').Replace('\n', ' '), match => "\\" + match.Value);
        }

        private static string TextOrFallback(string text, string fallback)
        {
            return string.IsNullOrWhiteSpace(text) ? fallback : text.Trim();
        }

        private static string CleanName(string name)
        {
            name = InvalidNameCharacters.Replace(name, "_").Trim().TrimEnd(' ', '.');
            if (string.IsNullOrWhiteSpace(name))
            {
                return "_";
            }

            return DeviceName.IsMatch(name) ? "_" + name : name;
        }

        private static string Shorten(string name, int limit)
        {
            if (name.Length <= limit)
            {
                return name;
            }

            int length = char.IsHighSurrogate(name[limit - 1]) ? limit - 1 : limit;
            return name.Substring(0, length).TrimEnd(' ', '.');
        }

        private static int GetNameLimit(string directory)
        {
            int parentLength = Path.Combine(directory, "_").Length - 1;
            return Math.Min(255, MaxOutlookPathLength - parentLength);
        }

        private static string CreateDirectory(string parent, string name)
        {
            string path = FindAvailablePath(parent, CleanName(name), string.Empty, GetNameLimit(parent));
            return Directory.CreateDirectory(path).FullName;
        }

        private static string FindAvailablePath(string directory, string name, string extension, int stemLimit, string prefix = "")
        {
            for (int number = 1; ; number++)
            {
                string suffix = number == 1 ? string.Empty : "-" + number.ToString(CultureInfo.InvariantCulture);
                if (stemLimit <= suffix.Length)
                {
                    throw new PathTooLongException("Der Zielpfad ist zu lang. Wählen Sie ein kürzeres Zielverzeichnis.");
                }

                string stem = Shorten(name, stemLimit - suffix.Length);
                string fileName = prefix + stem + suffix + extension;
                if (DeviceName.IsMatch(fileName) || fileName.Length == 0)
                {
                    fileName = "_" + Shorten(fileName, Math.Max(1, fileName.Length - 1));
                }

                string path = Path.Combine(directory, fileName);
                if (!File.Exists(path) && !Directory.Exists(path))
                {
                    return path;
                }
            }
        }

        private void TryExport(string operation, Action action)
        {
            try
            {
                action();
            }
            catch (Exception exception) when (exception is COMException || exception is IOException || exception is UnauthorizedAccessException)
            {
                Errors++;
                if (FirstError == null)
                {
                    FirstError = exception.Message;
                }

                SmartMoveAddIn.WriteDiagnostic(
                    "Markdown export (" + operation + "): " + exception.GetType().Name + " (" + exception.HResult + ")");
            }
        }
    }
}
