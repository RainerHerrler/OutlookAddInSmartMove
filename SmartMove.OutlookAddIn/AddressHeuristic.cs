using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SmartMove.OutlookAddIn
{
    internal static class AddressHeuristic
    {
        private const string RecipientSmtpProperty = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E";
        private const string SenderSmtpProperty = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";

        public static ISet<string> LoadOwnAddresses(Outlook.Application application)
        {
            var addresses = SmartMoveConfiguration.LoadOwnAddresses();
            Outlook.NameSpace session = null;
            Outlook.Accounts accounts = null;
            try
            {
                session = application.Session;
                accounts = session.Accounts;
                for (int index = 1; index <= accounts.Count; index++)
                {
                    Outlook.Account account = null;
                    try
                    {
                        account = accounts[index];
                        string address = Normalize(account.SmtpAddress);
                        if (address.Contains("@"))
                        {
                            addresses.Add(address);
                        }
                    }
                    catch (COMException)
                    {
                        // Keep configured aliases even if an account is unavailable.
                    }
                    finally
                    {
                        ReleaseCom(account);
                    }
                }
            }
            catch (COMException exception)
            {
                SmartMoveAddIn.WriteDiagnostic("Account address lookup failed: " + exception.Message);
            }
            finally
            {
                ReleaseCom(accounts);
                ReleaseCom(session);
            }
            return addresses;
        }

        public static string GetSenderAddress(Outlook.MailItem mailItem)
        {
            Outlook.PropertyAccessor accessor = null;
            Outlook.AddressEntry entry = null;
            Outlook.ExchangeUser user = null;
            try
            {
                try
                {
                    accessor = mailItem.PropertyAccessor;
                    string smtp = Normalize(accessor.GetProperty(SenderSmtpProperty) as string);
                    if (smtp.Contains("@"))
                    {
                        return smtp;
                    }
                }
                catch (COMException)
                {
                    // Resolve Exchange addresses through the address book below.
                }

                string address = Normalize(mailItem.SenderEmailAddress);
                if (address.Contains("@"))
                {
                    return address;
                }
                try
                {
                    entry = mailItem.Sender;
                    user = entry?.GetExchangeUser();
                    string smtp = Normalize(user?.PrimarySmtpAddress);
                    if (smtp.Contains("@"))
                    {
                        return smtp;
                    }
                    if (entry != null)
                    {
                        ReleaseCom(accessor);
                        accessor = null;
                        accessor = entry.PropertyAccessor;
                        smtp = Normalize(accessor.GetProperty(RecipientSmtpProperty) as string);
                        if (smtp.Contains("@"))
                        {
                            return smtp;
                        }
                    }
                }
                catch (COMException)
                {
                    // The original address remains usable for legacy statistics.
                }
                return address;
            }
            finally
            {
                ReleaseCom(user);
                ReleaseCom(entry);
                ReleaseCom(accessor);
            }
        }

        public static bool IsOutgoing(Outlook.MailItem mailItem, string senderAddress, ISet<string> ownAddresses)
        {
            if (IsOwnSender(senderAddress, ownAddresses))
            {
                return true;
            }

            // Sent Items also works for aliases and shared mailboxes not configured as accounts.
            object parent = null;
            Outlook.Store store = null;
            Outlook.MAPIFolder sentFolder = null;
            try
            {
                parent = mailItem.Parent;
                if (parent is Outlook.MAPIFolder folder)
                {
                    store = folder.Store;
                    sentFolder = store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderSentMail);
                    return sentFolder != null && string.Equals(folder.EntryID, sentFolder.EntryID, StringComparison.OrdinalIgnoreCase);
                }
            }
            catch (COMException)
            {
                // Some archive stores do not provide a Sent Items folder.
            }
            finally
            {
                ReleaseCom(sentFolder);
                ReleaseCom(store);
                ReleaseCom(parent);
            }
            return false;
        }

        public static bool IsOwnSender(string senderAddress, ISet<string> ownAddresses)
        {
            string normalizedAddress = Normalize(senderAddress);
            return !string.IsNullOrEmpty(normalizedAddress) &&
                ownAddresses != null &&
                ownAddresses.Contains(normalizedAddress);
        }

        public static string Normalize(string address)
        {
            return string.IsNullOrWhiteSpace(address) ? string.Empty : address.Trim().ToLowerInvariant();
        }

        public static IReadOnlyCollection<string> GetToAddresses(Outlook.MailItem mailItem)
        {
            var addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Outlook.Recipients recipients = null;
            try
            {
                recipients = mailItem.Recipients;
                for (int index = 1; index <= recipients.Count; index++)
                {
                    Outlook.Recipient recipient = null;
                    Outlook.PropertyAccessor accessor = null;
                    Outlook.AddressEntry entry = null;
                    Outlook.ExchangeUser exchangeUser = null;
                    try
                    {
                        recipient = recipients[index];
                        if (recipient.Type != (int)Outlook.OlMailRecipientType.olTo)
                        {
                            continue;
                        }

                        string address = string.Empty;
                        try
                        {
                            accessor = recipient.PropertyAccessor;
                            address = accessor.GetProperty(RecipientSmtpProperty) as string;
                        }
                        catch (COMException)
                        {
                            // Some recipient types do not expose the SMTP property.
                        }

                        if (string.IsNullOrWhiteSpace(address))
                        {
                            try
                            {
                                entry = recipient.AddressEntry;
                                if (entry != null)
                                {
                                    exchangeUser = entry.GetExchangeUser();
                                    address = exchangeUser?.PrimarySmtpAddress;
                                }
                            }
                            catch (COMException)
                            {
                                // Fall back to the recipient's regular address.
                            }
                        }

                        if (string.IsNullOrWhiteSpace(address))
                        {
                            address = recipient.Address;
                        }

                        address = Normalize(address);
                        if (address.Contains("@"))
                        {
                            addresses.Add(address);
                        }
                    }
                    catch (COMException)
                    {
                        // An unresolved recipient must not prevent the others from being counted.
                    }
                    finally
                    {
                        ReleaseCom(exchangeUser);
                        ReleaseCom(entry);
                        ReleaseCom(accessor);
                        ReleaseCom(recipient);
                    }
                }
            }
            finally
            {
                ReleaseCom(recipients);
            }

            return addresses;
        }

        private static void ReleaseCom(object value)
        {
            if (value != null && Marshal.IsComObject(value))
            {
                Marshal.ReleaseComObject(value);
            }
        }
    }
}
