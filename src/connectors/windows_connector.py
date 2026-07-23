"""
Windows Outlook connector using COM automation via pywin32.

# ============================================================================
# PATCHED FILE - Outlook Email MCP kit v2.4
# Base: Cam10001110101/mcp-server-outlook-email @ commit 2c546df (2026-01-25)
# Search for "PATCH v2.1" (Bug #3) and "PATCH v2.2" (new here) to see changes.
#
# v2.1 - Bug #3 (localized/German Outlook folder names): default folders are
#        resolved via the Store object (language-independent) plus German names
#        in the fallback.
#
# v2.2 - Bug #4 (wrong store resolved): account->store resolution no longer uses
#        loose substring matching (which wrongly matched the "Öffentliche Ordner
#        - <smtp>" Public Folders pseudo-store before the real mailbox, yielding
#        "No emails found in any mailbox"). It now resolves via
#        account.DeliveryStore, with an EXACT-name fallback that skips Public
#        Folders stores.
#      - Bug #5 (shared/secondary mailboxes invisible): mailboxes added under
#        another account's settings attach to the profile as Stores, not
#        Accounts, so Session.Accounts never saw them. get_mailboxes()/
#        get_mailbox() now also enumerate Namespace.Stores (real mail stores
#        only) and carry the Store in MailboxInfo.raw_handle.
#      - Bonus (Bug #7): corrected OlAccountType mapping in _get_account_type
#        (Exchange/M365 accounts report type 0 and were labelled "unknown").
#
# v2.4 - Non-ASCII normalization: comparison strings use \u00f6 escapes
#        (encoding-proof); the "Oe" transliteration in prose is replaced with
#        the real "Ö". Behaviour is unchanged (\u00f6 == literal ö).
#
# See docs/original-repo-bugs.md.
# Apply by copying patched-files/src/ over your repo clone's src/ (overwrite).
# ============================================================================

This is a refactored version of the original OutlookConnector.py that implements
the OutlookConnectorBase interface for cross-platform compatibility.
"""

import sys
import re
import logging
from datetime import datetime
from typing import List, Optional

import pytz

from .base import OutlookConnectorBase
from .mailbox_info import MailboxInfo

# Import EmailMetadata from parent
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from EmailMetadata import EmailMetadata

logger = logging.getLogger(__name__)


class WindowsOutlookConnector(OutlookConnectorBase):
    """
    Windows Outlook connector using COM automation.

    Uses win32com.client to interface with Microsoft Outlook via COM.
    Only available on Windows platforms with Outlook installed.
    """

    def __init__(
        self,
        process_deleted_items: bool = False,
        timezone: Optional[str] = None,
        **kwargs
    ):
        super().__init__(
            process_deleted_items=process_deleted_items,
            timezone=timezone,
            **kwargs
        )

        self.app = None
        self.outlook = None
        self.current_user = None

        if self.is_available:
            self._initialize_com()

    def _initialize_com(self) -> None:
        """Initialize COM connection to Outlook."""
        try:
            import win32com.client
            self.app = win32com.client.Dispatch("Outlook.Application")
            self.outlook = self.app.GetNamespace("MAPI")
            self.current_user = self.app.Session.CurrentUser
            logger.info("Windows Outlook COM connection established")
        except Exception as e:
            logger.error(f"Failed to initialize Outlook COM: {e}")
            self.app = None
            self.outlook = None
            self.current_user = None

    @property
    def provider_name(self) -> str:
        return "windows"

    @property
    def is_available(self) -> bool:
        """Check if Windows COM automation is available."""
        if sys.platform != "win32":
            return False
        try:
            import win32com.client
            return True
        except ImportError:
            return False

    def get_mailboxes(self) -> List[MailboxInfo]:
        """Get all available mailboxes from Outlook."""
        mailboxes = []
        if not self.outlook:
            return mailboxes

        seen_store_ids = set()

        try:
            for account in self.app.Session.Accounts:
                mailbox = MailboxInfo(
                    display_name=account.DisplayName,
                    email_address=getattr(account, 'SmtpAddress', account.DisplayName),
                    provider=self.provider_name,
                    account_type=self._get_account_type(account),
                    raw_handle=account
                )
                mailboxes.append(mailbox)
                # Remember the account's delivery store so we don't list it twice.
                try:
                    seen_store_ids.add(account.DeliveryStore.StoreID)
                except Exception:
                    pass
        except Exception as e:
            logger.error(f"Error getting mailboxes: {e}")

        # ===== PATCH v2.2 (Bug #5): also expose shared/secondary mailboxes =====
        # A mailbox added under another account's settings attaches to the profile
        # as an extra *Store* (Namespace.Stores), NOT as an Account, so the loop
        # above never sees it. Enumerate real mail stores not already covered by
        # an account and expose them as mailboxes, carrying the Store (not an
        # Account) in raw_handle.
        try:
            for store in self._enumerate_mail_stores():
                try:
                    store_id = store.StoreID
                except Exception:
                    store_id = None
                if store_id and store_id in seen_store_ids:
                    continue
                mailboxes.append(MailboxInfo(
                    display_name=store.DisplayName,
                    email_address=store.DisplayName,
                    provider=self.provider_name,
                    account_type="exchange",
                    raw_handle=store
                ))
                if store_id:
                    seen_store_ids.add(store_id)
        except Exception as e:
            logger.error(f"Error enumerating shared mailbox stores: {e}")
        # ===== END PATCH v2.2 =====

        return mailboxes

    def get_mailbox(self, name: str) -> Optional[MailboxInfo]:
        """Get a specific mailbox by name or email address."""
        if not self.outlook:
            return None

        name_lower = name.lower()
        try:
            for account in self.app.Session.Accounts:
                if (account.DisplayName.lower() == name_lower or
                    getattr(account, 'SmtpAddress', '').lower() == name_lower):
                    return MailboxInfo(
                        display_name=account.DisplayName,
                        email_address=getattr(account, 'SmtpAddress', account.DisplayName),
                        provider=self.provider_name,
                        account_type=self._get_account_type(account),
                        raw_handle=account
                    )
        except Exception as e:
            logger.error(f"Error getting mailbox '{name}': {e}")

        # ===== PATCH v2.2 (Bug #5): match shared/secondary mailboxes (Stores) =====
        try:
            for store in self._enumerate_mail_stores():
                if store.DisplayName.lower() == name_lower:
                    return MailboxInfo(
                        display_name=store.DisplayName,
                        email_address=store.DisplayName,
                        provider=self.provider_name,
                        account_type="exchange",
                        raw_handle=store
                    )
        except Exception as e:
            logger.error(f"Error getting shared mailbox '{name}': {e}")
        # ===== END PATCH v2.2 =====

        return None

    def _enumerate_mail_stores(self) -> List[object]:
        """
        Return Store objects that expose a real mail Inbox (PATCH v2.2, Bug #5).

        This is how shared/secondary mailboxes are discovered: they exist as
        Stores rather than Accounts. We filter out non-mail stores:
          - Public Folders ("Öffentliche Ordner - ...") -- GetDefaultFolder(6)
            raises "object not found" on them, and their name is skipped too;
          - internet-calendar / non-Exchange stores with no usable Inbox.
        A store qualifies iff GetDefaultFolder(olFolderInbox=6) returns a folder.
        """
        result = []
        try:
            stores = self.outlook.Stores
        except Exception:
            return result

        try:
            for store in stores:
                # Belt-and-suspenders: never treat a Public Folders store as mail.
                try:
                    sname = store.DisplayName.lower()
                except Exception:
                    sname = ""
                if sname.startswith("\u00f6ffentliche ordner") or sname.startswith("public folders"):
                    continue

                # Authoritative test: does it have a real default Inbox?
                try:
                    inbox = store.GetDefaultFolder(6)  # olFolderInbox
                except Exception:
                    inbox = None
                if inbox is not None:
                    result.append(store)
        except Exception:
            pass

        return result

    def _get_account_type(self, account) -> str:
        """Determine the account type from the COM Account object."""
        try:
            account_type = getattr(account, 'AccountType', None)
            # ===== PATCH v2.2 (Bug #7): correct OlAccountType mapping =====
            # OlAccountType: olExchange=0, olImap=1, olPop3=2, olHttp=3,
            #                olEas=4, olOtherAccount=5.
            # The original mapping used the wrong values and returned "unknown"
            # for Exchange/M365 accounts (which report type 0 -- confirmed in the
            # live profile dump).
            mapping = {
                0: "exchange",      # olExchange (incl. Microsoft 365)
                1: "imap",          # olImap
                2: "pop3",          # olPop3
                3: "microsoft365",  # olHttp (Outlook.com / HTTP)
                4: "exchange",      # olEas (Exchange ActiveSync)
            }
            if account_type in mapping:
                return mapping[account_type]
            # ===== END PATCH v2.2 =====
        except Exception:
            pass
        return "unknown"

    def _get_store_for_account(self, account) -> Optional[object]:
        """Resolve the MAPI store for a mailbox handle (PATCH v2.2)."""
        if not self.outlook:
            return None

        # ===== PATCH v2.2 (Bug #5): raw_handle may already BE a Store =====
        # Shared-mailbox MailboxInfos carry a Store (not an Account) in
        # raw_handle. A Store exposes GetDefaultFolder/ExchangeStoreType; an
        # Account does not. If we were handed a Store, use it directly.
        if hasattr(account, 'GetDefaultFolder') or hasattr(account, 'ExchangeStoreType'):
            return account
        # ===== END PATCH v2.2 (Bug #5) =====

        # ===== PATCH v2.2 (Bug #4): resolve via DeliveryStore, not substrings ==
        # The old code matched account<->store with loose substring rules, e.g.
        #     account_smtp in store_name
        # which matched the Public Folders pseudo-store
        #     "Öffentliche Ordner - speckle@<...>.onmicrosoft.com"
        # (its display name embeds the SMTP address) *before* the real mailbox
        # store, because that pseudo-store is enumerated first. GetDefaultFolder
        # then fails on Public Folders -> zero emails ("No emails found in any
        # mailbox"). DeliveryStore is the account's authoritative delivery store
        # and never points at Public Folders, so use it directly.
        try:
            delivery_store = account.DeliveryStore
            if delivery_store is not None:
                return delivery_store
        except Exception:
            pass

        # Fallback: EXACT name / SMTP match only, and never a Public Folders store.
        account_name = account.DisplayName.lower()
        account_smtp = getattr(account, 'SmtpAddress', '').lower()
        try:
            for store in self.outlook.Folders:
                store_name = store.Name.lower()
                if store_name.startswith("\u00f6ffentliche ordner") or store_name.startswith("public folders"):
                    continue
                if store_name == account_name:
                    return store
                if account_smtp and store_name == account_smtp:
                    return store
        except Exception:
            pass
        # ===== END PATCH v2.2 (Bug #4) =====

        return None

    def _get_folder_by_name(self, store, folder_name: str) -> Optional[object]:
        """Get a folder by name when GetDefaultFolder is unavailable."""
        if not store:
            return None

        # ===== PATCH v2.2: accept either a root Folder (.Folders) or a Store =====
        # _get_store_for_account can now return a Store object (DeliveryStore or a
        # shared-mailbox Store), which has no .Folders; use its root folder then.
        try:
            folders = store.Folders
        except Exception:
            try:
                folders = store.GetRootFolder().Folders
            except Exception:
                return None
        # ===== END PATCH v2.2 =====

        try:
            for subfolder in folders:
                if subfolder.Name == folder_name:
                    return subfolder
                # Handle common variations
                name_lower = subfolder.Name.lower()
                # ===== PATCH v2.1 (Bug #3): added German folder names =====
                if folder_name == "Inbox" and name_lower in ['inbox', 'boite de reception', 'posteingang']:
                    return subfolder
                if folder_name == "Sent Items" and name_lower in ['sent items', 'sent', 'gesendete elemente', 'gesendete objekte']:
                    return subfolder
                if folder_name == "Deleted Items" and name_lower in ['deleted items', 'trash', 'gel\u00f6schte elemente', 'gel\u00f6schte objekte']:
                    return subfolder
                # ===== END PATCH v2.1 =====
        except Exception:
            pass
        return None

    def _is_folder_in_store(self, folder, store) -> bool:
        """Verify a folder belongs to the expected store by comparing StoreIDs."""
        if not folder or not store:
            return False
        try:
            return folder.StoreID == store.StoreID
        except Exception:
            return False

    @staticmethod
    def clean_email_body(body: str) -> str:
        """Clean email body by removing problematic content."""
        if not body:
            return ""

        body = str(body)

        # Remove problematic characters and normalize
        body = re.sub(r'[\x00-\x1F\x7F-\x9F]', '', body)
        body = re.sub(r'\r\n|\r|\n', ' ', body)
        body = re.sub(r'\s+', ' ', body)

        # Remove email markers that could break JSON
        body = re.sub(r'From:.*?Sent:.*?(?=\w)', '', body, flags=re.IGNORECASE | re.DOTALL)
        body = re.sub(r'>{2,}.*?(?=\w)', '', body, flags=re.MULTILINE)
        body = re.sub(r'(-{3,}|_{3,}) ?Forwarded message ?(-{3,}|_{3,})', '', body)

        # Escape special characters
        body = body.replace('\\', '\\\\')
        body = body.replace('"', '\\"')
        body = body.replace('\t', ' ')

        return body.strip()

    def to_utc(self, dt) -> datetime:
        """Convert a datetime to UTC."""
        try:
            if dt.tzinfo is None or dt.tzinfo.utcoffset(dt) is None:
                local_tz = self._get_timezone()
                local_dt = local_tz.localize(dt)
                return local_dt.astimezone(pytz.utc)
            else:
                return dt.astimezone(pytz.utc)
        except Exception:
            raise

    def get_emails_within_date_range(
        self,
        folder_names: List[str],
        start_date: str,
        end_date: str,
        mailboxes: List[MailboxInfo]
    ) -> List[EmailMetadata]:
        """Retrieve emails within a date range from specified folders."""
        email_data = []

        # Define folder IDs
        folder_ids = {
            "Inbox": 6,        # olFolderInbox
            "Sent Items": 5,   # olFolderSentMail
            "Deleted Items": 3 # olFolderDeletedItems
        }

        # Convert dates for filtering
        local_tz = self._get_timezone()
        start_utc = local_tz.localize(
            datetime.fromisoformat(start_date).replace(hour=0, minute=0, second=0)
        ).astimezone(pytz.UTC)
        end_utc = local_tz.localize(
            datetime.fromisoformat(end_date).replace(hour=23, minute=59, second=59)
        ).astimezone(pytz.UTC)

        for mailbox_info in mailboxes:
            # Get the raw COM account object
            account = mailbox_info.raw_handle
            if account is None:
                continue

            try:
                store = self._get_store_for_account(account)
                if store is None:
                    continue

                for folder_name in folder_names:
                    # Skip Deleted Items if not enabled
                    if folder_name == "Deleted Items" and not self.process_deleted_items:
                        continue

                    folder_id = folder_ids.get(folder_name)
                    if not folder_id:
                        continue

                    # ===== PATCH v2.1 (Bug #3: localized folder names) =====
                    # Original called store.GetDefaultFolder(folder_id) directly, but
                    # `store` is often a root Folder (no GetDefaultFolder), so it fell
                    # through to a name lookup that only knew English/French -> German
                    # Outlook (Posteingang / Gesendete Elemente) matched nothing.
                    # Fix: resolve via the Store object (by folder TYPE, language-neutral).
                    folder = None
                    try:
                        try:
                            mapi_store = store.Store   # root Folder -> its Store
                        except Exception:
                            mapi_store = store         # already a Store
                        folder = mapi_store.GetDefaultFolder(folder_id)
                    except Exception:
                        folder = None

                    # Fallback to name lookup (renamed folders / edge cases)
                    if folder is None:
                        folder = self._get_folder_by_name(store, folder_name)
                    # ===== END PATCH v2.1 =====

                    if folder is None:
                        continue

                    if folder.Items.Count > 0:
                        items = folder.Items

                        for i in range(1, items.Count + 1):
                            try:
                                email = items.Item(i)
                                if hasattr(email, 'ReceivedTime'):
                                    # Check date range
                                    email_time = self.to_utc(email.ReceivedTime)
                                    if not (start_utc <= email_time <= end_utc):
                                        continue

                                    # Convert dates
                                    received_datetime = self.to_utc(email.ReceivedTime)
                                    sent_datetime = self.to_utc(email.SentOn) if hasattr(email, 'SentOn') and email.SentOn else None

                                    # Get recipients
                                    to = getattr(email, 'To', '')
                                    if not isinstance(to, str):
                                        to = '; '.join(r.Name for r in email.Recipients if hasattr(r, 'Name'))

                                    # Get sender email
                                    sender_email = getattr(email, 'SenderEmailAddress', '')
                                    if '/O=EXCHANGELABS/' in sender_email.upper():
                                        if hasattr(email, 'Recipients'):
                                            for j in range(1, email.Recipients.Count + 1):
                                                recipient = email.Recipients.Item(j)
                                                if hasattr(recipient, 'Type') and recipient.Type == 1:
                                                    sender_email = getattr(recipient, 'Address', sender_email)
                                                    break

                                    # Get attachments
                                    attachments = []
                                    if hasattr(email, 'Attachments') and email.Attachments.Count > 0:
                                        attachments = [att.FileName for att in email.Attachments]

                                    # Clean body
                                    body = self.clean_email_body(getattr(email, 'Body', ''))

                                    email_metadata = EmailMetadata(
                                        AccountName=mailbox_info.display_name,
                                        Entry_ID=email.EntryID,
                                        Folder=folder_name,
                                        Subject=email.Subject,
                                        SenderName=getattr(email, 'SenderName', ''),
                                        SenderEmailAddress=sender_email,
                                        ReceivedTime=received_datetime,
                                        SentOn=sent_datetime,
                                        To=to,
                                        Body=body,
                                        Attachments=attachments,
                                        IsMarkedAsTask=getattr(email, 'IsMarkedAsTask', False),
                                        UnRead=getattr(email, 'UnRead', False),
                                        Categories='; '.join(email.Categories) if hasattr(email, 'Categories') else ''
                                    )
                                    email_data.append(email_metadata)

                            except Exception as e:
                                logger.debug(f"Error processing email: {e}")
                                continue

            except Exception as e:
                logger.error(f"Error processing mailbox {mailbox_info.display_name}: {e}")
                continue

        return email_data
