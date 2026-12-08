#pragma warning disable CS1591 // self-describing MAPI property-id constants
namespace PstBuilder.Messaging
{
    /// <summary>
    /// In plain words: the numeric labels for the fields we set — Subject, Sender, Size, and friends.
    /// MAPI property ids (the upper 16 bits of a property tag). Names follow [MS-OXPROPS]. Only the
    /// subset used by the store/folder/message/recipient builders is listed.
    /// </summary>
    public static class PropertyTags
    {
        // Message store (MS-PST 2.4.3).
        public const ushort RecordKey = 0x0FF9;             // PtypBinary
        public const ushort DisplayName = 0x3001;           // PtypString
        public const ushort IpmSubTreeEntryId = 0x35E0;     // PtypBinary
        public const ushort IpmWastebasketEntryId = 0x35E3; // PtypBinary
        public const ushort FinderEntryId = 0x35E7;         // PtypBinary
        public const ushort IpmOutboxEntryId = 0x35E2;      // PtypBinary
        public const ushort IpmSentMailEntryId = 0x35E4;    // PtypBinary

        // Default folders other than the mail ones, named on the root folder and the Inbox (MS-OXOSFLD 2.2.3).
        public const ushort IpmAppointmentEntryId = 0x36D0; // PtypBinary
        public const ushort IpmContactEntryId = 0x36D1;     // PtypBinary
        public const ushort IpmJournalEntryId = 0x36D2;     // PtypBinary
        public const ushort IpmNoteEntryId = 0x36D3;        // PtypBinary
        public const ushort IpmTaskEntryId = 0x36D4;        // PtypBinary
        public const ushort IpmDraftsEntryId = 0x36D7;      // PtypBinary

        // Folder (MS-PST 2.4.4).
        public const ushort ContentCount = 0x3602;          // PtypInteger32
        public const ushort ContentUnreadCount = 0x3603;    // PtypInteger32
        public const ushort Subfolders = 0x360A;            // PtypBoolean
        public const ushort ContainerClass = 0x3613;        // PtypString (IPF.Contact, IPF.Appointment, …)
        public const ushort PstHiddenCount = 0x6635;        // PtypInteger32
        public const ushort PstHiddenUnread = 0x6636;       // PtypInteger32

        // Message store extras (MS-PST 2.4.3) — observed in a real blank Outlook store.
        public const ushort PstPassword = 0x67FF;           // PtypInteger32 (0 = no password)
        public const ushort ValidFolderMask = 0x35DF;       // PtypInteger32 (which IPM folders exist)
        public const ushort ReplVersionHistory = 0x0E34;    // PtypBinary
        public const ushort ReplFlags = 0x0E38;             // PtypInteger32
        public const ushort PstLrNoRestrictions = 0x6633;   // PtypBoolean
        public const ushort PstIdsToPids = 0x66FA;          // PtypInteger32 (store-internal)
        public const ushort PstStoreVersion = 0x66FC;       // PtypInteger32 (store-internal)

        // ValidFolderMask bits (MS-PST 2.4.3.1): which special folders the store advertises.
        public const int FolderMaskIpmSubtree = 0x1;
        public const int FolderMaskInbox = 0x2;
        public const int FolderMaskOutbox = 0x4;
        public const int FolderMaskWastebasket = 0x8;
        public const int FolderMaskSentmail = 0x10;
        public const int FolderMaskViews = 0x20;
        public const int FolderMaskCommonViews = 0x40;
        public const int FolderMaskFinder = 0x80;

        // Contents-table template extras (MS-PST 2.4.4.5).
        public const ushort MessageStatus = 0x0E17;         // PtypInteger32
        public const ushort ConversationTopic = 0x0070;     // PtypString
        public const ushort ConversationIndex = 0x0071;     // PtypBinary
        public const ushort TransportMessageHeaders = 0x007D; // PtypString (the internet headers)
        public const ushort InternetReferences = 0x1039;    // PtypString (the References header)
        public const ushort InReplyToId = 0x1042;           // PtypString (the In-Reply-To header)
        public const ushort ReceiveFolderNid = 0x6605;      // PtypInteger32 (receive folder table)

        // Recipient-table template extras (MS-PST 2.4.5.3).
        public const ushort Responsibility = 0x0E0F;        // PtypBoolean
        public const ushort DisplayType = 0x3900;           // PtypInteger32
        public const ushort AddressBookDisplayNamePrintable = 0x39FF; // PtypString (PidTag7BitDisplayName)
        public const ushort SendRichInfo = 0x3A40;          // PtypBoolean

        // Contact (standard tags; e-mail/IM live in PSETID_Address named props).
        public const ushort GivenName = 0x3A06;             // PtypString
        public const ushort Surname = 0x3A11;               // PtypString
        public const ushort CompanyName = 0x3A16;           // PtypString
        public const ushort JobTitle = 0x3A17;              // PtypString
        public const ushort BusinessTelephoneNumber = 0x3A08; // PtypString
        public const ushort HomeTelephoneNumber = 0x3A09;   // PtypString
        public const ushort MobileTelephoneNumber = 0x3A1C; // PtypString
        public const ushort Generation = 0x3A05;            // PtypString (name suffix)
        public const ushort DepartmentName = 0x3A18;        // PtypString
        public const ushort OfficeLocation = 0x3A19;        // PtypString
        public const ushort Business2TelephoneNumber = 0x3A1B; // PtypString
        public const ushort OtherTelephoneNumber = 0x3A1F;  // PtypString
        public const ushort BusinessFaxNumber = 0x3A24;     // PtypString
        public const ushort Assistant = 0x3A30;             // PtypString
        public const ushort WeddingAnniversary = 0x3A41;    // PtypTime
        public const ushort Birthday = 0x3A42;              // PtypTime
        public const ushort MiddleName = 0x3A44;            // PtypString
        public const ushort DisplayNamePrefix = 0x3A45;     // PtypString (title)
        public const ushort SpouseName = 0x3A48;            // PtypString
        public const ushort ManagerName = 0x3A4E;           // PtypString
        public const ushort Nickname = 0x3A4F;              // PtypString
        public const ushort BusinessHomePage = 0x3A51;      // PtypString
        public const ushort HomeAddressCity = 0x3A59;       // PtypString
        public const ushort HomeAddressCountry = 0x3A5A;    // PtypString
        public const ushort HomeAddressPostalCode = 0x3A5B; // PtypString
        public const ushort HomeAddressStateOrProvince = 0x3A5C; // PtypString
        public const ushort HomeAddressStreet = 0x3A5D;     // PtypString
        public const ushort OtherAddressCity = 0x3A5F;      // PtypString
        public const ushort OtherAddressCountry = 0x3A60;   // PtypString
        public const ushort OtherAddressPostalCode = 0x3A61; // PtypString
        public const ushort OtherAddressStateOrProvince = 0x3A62; // PtypString
        public const ushort OtherAddressStreet = 0x3A63;    // PtypString

        // Appointment (standard tags; the rest live in PSETID_Appointment named props).
        public const ushort StartDate = 0x0060;             // PtypTime
        public const ushort EndDate = 0x0061;               // PtypTime

        // Message (MS-PST 2.4.5).
        public const ushort MessageClass = 0x001A;          // PtypString
        public const ushort Importance = 0x0017;            // PtypInteger32
        public const ushort Sensitivity = 0x0036;           // PtypInteger32
        public const ushort Subject = 0x0037;               // PtypString
        public const ushort ClientSubmitTime = 0x0039;      // PtypTime
        public const ushort SentRepresentingSearchKey = 0x003B; // PtypBinary
        public const ushort SentRepresentingEntryId = 0x0041; // PtypBinary
        public const ushort SentRepresentingName = 0x0042;  // PtypString (the "From" column)
        public const ushort ReplyRecipientEntries = 0x004F; // PtypBinary (the Reply-To addresses)
        public const ushort ReplyRecipientNames = 0x0050;   // PtypString
        public const ushort SentRepresentingAddressType = 0x0064; // PtypString
        public const ushort SenderEntryId = 0x0C19;         // PtypBinary
        public const ushort SenderSearchKey = 0x0C1D;       // PtypBinary
        public const ushort SenderAddressType = 0x0C1E;     // PtypString
        public const ushort SenderSmtpAddress = 0x5D01;     // PtypString
        public const ushort SentRepresentingSmtpAddress = 0x5D02; // PtypString
        public const ushort RecipientTrackStatus = 0x5FFF;  // PtypInteger32 (an attendee's answer)
        public const ushort SentRepresentingEmailAddress = 0x0065; // PtypString
        public const ushort SenderName = 0x0C1A;            // PtypString
        public const ushort SenderEmailAddress = 0x0C1F;    // PtypString
        public const ushort DisplayBcc = 0x0E02;            // PtypString
        public const ushort DisplayCc = 0x0E03;             // PtypString
        public const ushort DisplayTo = 0x0E04;             // PtypString
        public const ushort MessageDeliveryTime = 0x0E06;   // PtypTime
        public const ushort MessageFlags = 0x0E07;          // PtypInteger32
        public const ushort MessageSize = 0x0E08;           // PtypInteger32
        public const ushort ToDoItemFlags = 0x0E2B;         // PtypInteger32 (follow-up flag: shown in the To-Do list)
        public const ushort Body = 0x1000;                  // PtypString
        public const ushort Html = 0x1013;                  // PtypBinary (HTML body)
        public const ushort NativeBody = 0x1016;            // PtypInteger32 (1=plain, 2=RTF, 3=HTML)
        public const ushort InternetMessageId = 0x1035;     // PtypString (the Message-ID header)
        public const ushort FlagStatus = 0x1090;            // PtypInteger32 (follow-up flag: 1=complete, 2=flagged)
        public const ushort FlagCompleteTime = 0x1091;      // PtypTime
        public const ushort FollowupIcon = 0x1095;          // PtypInteger32 (follow-up flag colour)
        public const ushort InternetCodepage = 0x3FDE;      // PtypInteger32 (code page of the HTML body)
        public const ushort CreationTime = 0x3007;          // PtypTime
        public const ushort LastModificationTime = 0x3008;  // PtypTime
        public const ushort SearchKey = 0x300B;             // PtypBinary

        // Attachment object / table (MS-PST 2.4.6).
        public const ushort AttachSize = 0x0E20;            // PtypInteger32
        public const ushort AttachNumber = 0x0E21;          // PtypInteger32
        public const ushort AttachDataBinary = 0x3701;      // PtypBinary
        public const ushort AttachDataObject = 0x3701;      // PtypObject (an attached message)
        public const ushort AttachmentHidden = 0x7FFE;      // PtypBoolean (not shown in the attachment list)
        public const ushort AttachFilename = 0x3704;        // PtypString (short name)
        public const ushort AttachMethod = 0x3705;          // PtypInteger32
        public const ushort AttachLongFilename = 0x3707;    // PtypString
        public const ushort RenderingPosition = 0x370B;     // PtypInteger32
        public const ushort AttachMimeTag = 0x370E;         // PtypString
        public const ushort AttachContentId = 0x3712;       // PtypString
        public const ushort AttachFlags = 0x3714;           // PtypInteger32
        public const ushort AttachmentContactPhoto = 0x7FFF; // PtypBoolean (the attachment is the contact's picture)

        // Recipient (MS-PST 2.4.5.3).
        public const ushort RecipientType = 0x0C15;         // PtypInteger32
        public const ushort ObjectType = 0x0FFE;            // PtypInteger32
        public const ushort EntryId = 0x0FFF;               // PtypBinary
        public const ushort AddressType = 0x3002;           // PtypString
        public const ushort EmailAddress = 0x3003;          // PtypString
        public const ushort RecipientFlags = 0x5FFD;        // PtypInteger32

        // Name-to-id map (MS-PST 2.4.7).
        public const ushort NameidBucketCount = 0x0001;     // PtypInteger32
        public const ushort NameidStreamGuid = 0x0002;      // PtypBinary
        public const ushort NameidStreamEntry = 0x0003;     // PtypBinary
        public const ushort NameidStreamString = 0x0004;    // PtypBinary
        public const ushort NameidBucketBase = 0x1000;      // hash buckets: 0x1000 + index (PtypBinary)

        // Common values.
        public const int MsgFlagRead = 0x01;
        public const int MsgFlagUnsent = 0x08;   // a draft: Outlook opens it for editing
        public const int MsgFlagFromMe = 0x20;   // sent by the owner of the mailbox
        public const int MsgFlagHasAttach = 0x10;
        public const int RecipTypeTo = 0x01;
        public const int RecipFlagSendable = 0x01;
        public const int RecipFlagOrganizer = 0x02;
        public const int RecipTypeCc = 0x02;
        public const int RecipTypeBcc = 0x03;
        public const int ImportanceLow = 0;
        public const int ImportanceNormal = 1;
        public const int ImportanceHigh = 2;
        public const int SensitivityNormal = 0;
        public const int SensitivityPersonal = 1;
        public const int SensitivityPrivate = 2;
        public const int SensitivityConfidential = 3;
        public const int FlagStatusComplete = 1;
        public const int FlagStatusFlagged = 2;
        public const int FollowupIconRed = 6;
        public const int ToDoTimeFlagged = 0x01;
        public const int CodepageUtf8 = 65001;
        public const int ObjectTypeMailUser = 0x06;
        public const int ObjectTypeAttachment = 0x07;
        public const int AttachByValue = 0x01;
        public const int AttachEmbeddedMessage = 0x05;
        public const int RenderingPositionNone = unchecked((int)0xFFFFFFFF);
        public const int AttachFlagMhtmlRef = 0x04; // ATT_MHTML_REF: attachment is referenced by the HTML body
    }
}
