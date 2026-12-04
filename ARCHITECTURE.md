# OutlookPOSH — Architecture Document

## Overview

OutlookPOSH is a PowerShell COM automation module for Microsoft Outlook, designed for AI agent consumption. It follows the same architectural patterns as ExcelPOSH, PowerPointPOSH, WordPOSH, and AccessPOSH.

**Target: ~80–100 public functions across 13 domain files.**

---

## Directory Structure

```
MSOutlook-agent/
├── OutlookPOSH/
│   ├── OutlookPOSH.psd1             # Module manifest
│   ├── OutlookPOSH.psm1             # Root loader: constants, session state, dot-source
│   ├── Private/
│   │   ├── Session.ps1              # Connect-OutlookSession, Test-OutlookAlive, Disconnect-OutlookSession
│   │   └── Utilities.ps1            # ConvertTo-OutlookSafeValue, Format-OutlookOutput, Resolve-EnumValue, Build-DASLFilter
│   └── Public/
│       ├── AccountOps.ps1           # List accounts, get account info, list stores
│       ├── ApplicationOps.ps1       # Get app info, get tip
│       ├── AttachmentOps.ps1        # List/save/add/remove attachments
│       ├── CalendarOps.ps1          # Get/create/update/delete appointments, meetings
│       ├── CategoryOps.ps1          # List/create/delete/apply categories
│       ├── ContactOps.ps1           # Get/create/update/delete contacts, dist lists
│       ├── ExportOps.ps1            # Save as MSG/ICS/VCF/HTML + action-item markdown report
│       ├── FolderOps.ps1            # List/create/rename/delete/navigate folders
│       ├── MailOps.ps1              # Get/send/reply/forward/move/delete mail
│       ├── MetadataOps.ps1          # Item properties, user properties, headers
│       ├── RuleOps.ps1              # List/create/delete/enable rules
│       ├── SearchOps.ps1            # DASL filter, find by subject/sender/date
│       └── TaskOps.ps1              # Get/create/update/complete/delete tasks
├── Tests/
│   ├── OutlookPOSH.Module.Tests.ps1
│   ├── AccountOps.Tests.ps1
│   ├── ApplicationOps.Tests.ps1
│   ├── AttachmentOps.Tests.ps1
│   ├── CalendarOps.Tests.ps1
│   ├── CategoryOps.Tests.ps1
│   ├── ContactOps.Tests.ps1
│   ├── ExportOps.Tests.ps1
│   ├── FolderOps.Tests.ps1
│   ├── MailOps.Tests.ps1
│   ├── MetadataOps.Tests.ps1
│   ├── RuleOps.Tests.ps1
│   ├── SearchOps.Tests.ps1
│   └── TaskOps.Tests.ps1
├── .agent.md
├── ARCHITECTURE.md
├── README.md
├── RUBBER_DUCK.md
└── todo.md
```

---

## COM Object Model Map

```
Outlook.Application (ProgID)
├── .Version              → String (e.g., "16.0.xxxxx")
├── .Name                 → "Microsoft Outlook"
├── .Session              → NameSpace (synonym for GetNamespace)
├── .GetNamespace("MAPI") → NameSpace
│   ├── .CurrentUser        → Recipient
│   ├── .Accounts           → Accounts collection
│   │   └── .Item(i)        → Account (.DisplayName, .SmtpAddress, .AccountType)
│   ├── .Stores             → Stores collection
│   │   └── .Item(i)        → Store (.DisplayName, .FilePath, .StoreKind)
│   ├── .GetDefaultFolder(olFolderXxx) → Folder
│   ├── .GetSharedDefaultFolder(recipient, olFolderXxx) → Folder
│   └── .Folders            → Folders collection (top-level stores)
│       └── .Item(i)        → Folder
│           ├── .Name, .FolderPath, .DefaultItemType
│           ├── .Items       → Items collection
│           │   ├── .Count
│           │   ├── .Item(i) → MailItem | AppointmentItem | ContactItem | TaskItem | ...
│           │   ├── .Restrict(filter) → filtered Items
│           │   ├── .Find(filter) → single item
│           │   ├── .FindNext() → next matching item
│           │   └── .Sort(property, descending)
│           └── .Folders     → sub-Folders collection
├── .CreateItem(olItemType) → new MailItem | AppointmentItem | ContactItem | TaskItem
├── .ActiveExplorer()       → Explorer (main Outlook window)
├── .ActiveInspector()      → Inspector (item detail window)
└── .AdvancedSearch(scope, filter, searchSubFolders, tag) → Search (async)

MailItem (Class = 43)
├── .Subject, .Body, .HTMLBody
├── .BodyFormat             → OlBodyFormat
├── .To, .CC, .BCC          → semicolon-delimited strings
├── .SenderName, .SenderEmailAddress
├── .Recipients             → Recipients collection
│   └── .Item(i)            → Recipient (.Name, .Address, .Type)
├── .Attachments            → Attachments collection
│   └── .Item(i)            → Attachment (.FileName, .Size, .Type)
├── .ReceivedTime, .SentOn, .CreationTime
├── .Importance             → OlImportance
├── .Sensitivity            → OlSensitivity
├── .UnRead                 → Boolean
├── .FlagStatus             → OlFlagStatus
├── .Categories             → String (comma-delimited)
├── .ConversationID, .ConversationTopic
├── .Size                   → Long (bytes)
├── .EntryID                → String (unique ID)
├── .Send(), .Reply(), .ReplyAll(), .Forward() → action items
├── .Move(destFolder), .Copy() → organizational
├── .Delete()
├── .SaveAs(path, olSaveAsType)
└── .Save()

AppointmentItem (Class = 26)
├── .Subject, .Body, .Location
├── .Start, .End            → DateTime
├── .Duration               → Long (minutes)
├── .AllDayEvent            → Boolean
├── .BusyStatus             → OlBusyStatus
├── .MeetingStatus          → OlMeetingStatus
├── .ResponseStatus         → OlResponseStatus
├── .Organizer              → String
├── .RequiredAttendees, .OptionalAttendees → semicolon-delimited strings
├── .Resources              → String
├── .Importance, .Sensitivity
├── .Categories
├── .IsRecurring            → Boolean
├── .GetRecurrencePattern() → RecurrencePattern
│   ├── .RecurrenceType     → OlRecurrenceType
│   ├── .Interval, .DayOfWeekMask, .DayOfMonth
│   ├── .PatternStartDate, .PatternEndDate
│   ├── .NoEndDate          → Boolean
│   └── .GetOccurrence(date) → AppointmentItem (single occurrence)
├── .ReminderSet, .ReminderMinutesBeforeStart
├── .IsOnlineMeeting        → Boolean
├── .EntryID
├── .Save(), .Send() (for meetings), .Delete()
└── .SaveAs(path, olSaveAsType)

ContactItem (Class = 40)
├── .FullName, .FirstName, .LastName, .MiddleName
├── .CompanyName, .Department, .JobTitle
├── .Email1Address, .Email2Address, .Email3Address
├── .Email1DisplayName, .Email2DisplayName
├── .BusinessTelephoneNumber, .HomeTelephoneNumber, .MobileTelephoneNumber
├── .BusinessFaxNumber
├── .BusinessAddress, .HomeAddress, .MailingAddress
├── .BusinessAddressStreet, .BusinessAddressCity, .BusinessAddressState, .BusinessAddressPostalCode
├── .Categories, .Importance
├── .Birthday                → DateTime
├── .FileAs                  → String (sort/display name)
├── .EntryID
├── .Save(), .Delete()
└── .SaveAs(path, olSaveAsType)

TaskItem (Class = 48)
├── .Subject, .Body
├── .StartDate, .DueDate     → DateTime
├── .DateCompleted           → DateTime
├── .Status                  → OlTaskStatus
├── .PercentComplete         → Long (0-100)
├── .Importance, .Sensitivity
├── .Categories
├── .Owner                   → String
├── .ReminderSet, .ReminderTime
├── .IsRecurring             → Boolean
├── .EntryID
├── .MarkComplete()
├── .Save(), .Delete()
└── .SaveAs(path, olSaveAsType)

DistListItem (Class = 69)
├── .DLName                 → String
├── .MemberCount            → Long
├── .GetMember(index)       → Recipient
├── .AddMember(recipient)
├── .RemoveMember(recipient)
├── .Categories
├── .EntryID
└── .Save(), .Delete()
```

---

## Constants Map (Outlook Enums → PowerShell Hashtables)

All constants defined as `$script:OL_*` hashtables in `OutlookPOSH.psm1`.

### OL_ITEM_TYPE (OlItemType)
```powershell
$script:OL_ITEM_TYPE = @{
    mail        = 0   # olMailItem
    appointment = 1   # olAppointmentItem
    contact     = 2   # olContactItem
    task        = 3   # olTaskItem
    journal     = 4   # olJournalItem
    note        = 5   # olNoteItem
    post        = 6   # olPostItem
    distList    = 7   # olDistributionListItem
}
```

### OL_DEFAULT_FOLDER (OlDefaultFolders)
```powershell
$script:OL_DEFAULT_FOLDER = @{
    deletedItems  = 3    # olFolderDeletedItems
    outbox        = 4    # olFolderOutbox
    sentMail      = 5    # olFolderSentMail
    inbox         = 6    # olFolderInbox
    calendar      = 9    # olFolderCalendar
    contacts      = 10   # olFolderContacts
    journal       = 11   # olFolderJournal
    notes         = 12   # olFolderNotes
    tasks         = 13   # olFolderTasks
    drafts        = 16   # olFolderDrafts
    conflicts     = 19   # olFolderConflicts
    syncIssues    = 20   # olFolderSyncIssues
    localFailures = 21   # olFolderLocalFailures
    serverFailures= 22   # olFolderServerFailures
    junk          = 23   # olFolderJunk
    rssFeeds      = 25   # olFolderRssFeeds
    toDo          = 28   # olFolderToDo
    managedEmail  = 29   # olFolderManagedEmail
    suggestedContacts = 30 # olFolderSuggestedContacts
}
```

### OL_IMPORTANCE (OlImportance)
```powershell
$script:OL_IMPORTANCE = @{
    low    = 0   # olImportanceLow
    normal = 1   # olImportanceNormal
    high   = 2   # olImportanceHigh
}
```

### OL_SENSITIVITY (OlSensitivity)
```powershell
$script:OL_SENSITIVITY = @{
    normal       = 0   # olNormal
    personal     = 1   # olPersonal
    private      = 2   # olPrivate
    confidential = 3   # olConfidential
}
```

### OL_BODY_FORMAT (OlBodyFormat)
```powershell
$script:OL_BODY_FORMAT = @{
    unspecified = 0   # olFormatUnspecified
    plain       = 1   # olFormatPlain
    html        = 2   # olFormatHTML
    richText    = 3   # olFormatRichText
}
```

### OL_BUSY_STATUS (OlBusyStatus)
```powershell
$script:OL_BUSY_STATUS = @{
    free             = 0   # olFree
    tentative        = 1   # olTentative
    busy             = 2   # olBusy
    outOfOffice      = 3   # olOutOfOffice
    workingElsewhere = 4   # olWorkingElsewhere
}
```

### OL_MEETING_STATUS (OlMeetingStatus)
```powershell
$script:OL_MEETING_STATUS = @{
    nonMeeting           = 0   # olNonMeeting
    meeting              = 1   # olMeeting
    received             = 3   # olMeetingReceived
    canceled             = 5   # olMeetingCanceled
    receivedAndCanceled  = 7   # olMeetingReceivedAndCanceled
}
```

### OL_RESPONSE_STATUS (OlResponseStatus)
```powershell
$script:OL_RESPONSE_STATUS = @{
    none         = 0   # olResponseNone
    organized    = 1   # olResponseOrganized
    tentative    = 2   # olResponseTentative
    accepted     = 3   # olResponseAccepted
    declined     = 4   # olResponseDeclined
    notResponded = 5   # olResponseNotResponded
}
```

### OL_MAIL_RECIPIENT_TYPE (OlMailRecipientType)
```powershell
$script:OL_MAIL_RECIPIENT_TYPE = @{
    originator = 0   # olOriginator
    to         = 1   # olTo
    cc         = 2   # olCC
    bcc        = 3   # olBCC
}
```

### OL_MEETING_RECIPIENT_TYPE (OlMeetingRecipientType)
```powershell
$script:OL_MEETING_RECIPIENT_TYPE = @{
    organizer = 0   # olOrganizer
    required  = 1   # olRequired
    optional  = 2   # olOptional
    resource  = 3   # olResource
}
```

### OL_TASK_STATUS (OlTaskStatus)
```powershell
$script:OL_TASK_STATUS = @{
    notStarted = 0   # olTaskNotStarted
    inProgress = 1   # olTaskInProgress
    complete   = 2   # olTaskComplete
    waiting    = 3   # olTaskWaiting
    deferred   = 4   # olTaskDeferred
}
```

### OL_SAVE_AS_TYPE (OlSaveAsType)
```powershell
$script:OL_SAVE_AS_TYPE = @{
    txt        = 0   # olTXT
    rtf        = 1   # olRTF
    template   = 2   # olTemplate
    msg        = 3   # olMSG
    doc        = 4   # olDoc
    html       = 5   # olHTML
    vCard      = 6   # olVCard
    vCal       = 7   # olVCal
    iCal       = 8   # olICal
    msgUnicode = 9   # olMSGUnicode
    mhtml      = 10  # olMHTML
}
```

### OL_ATTACHMENT_TYPE (OlAttachmentType)
```powershell
$script:OL_ATTACHMENT_TYPE = @{
    byValue      = 1   # olByValue
    byReference  = 4   # olByReference (deprecated since 2007)
    embeddedItem = 5   # olEmbeddeditem
    ole          = 6   # olOLE
}
```

### OL_FLAG_STATUS (OlFlagStatus)
```powershell
$script:OL_FLAG_STATUS = @{
    noFlag       = 0   # olNoFlag
    flagComplete = 1   # olFlagComplete
    flagMarked   = 2   # olFlagMarked
}
```

### OL_RECURRENCE_TYPE (OlRecurrenceType)
```powershell
$script:OL_RECURRENCE_TYPE = @{
    daily    = 0   # olRecursDaily
    weekly   = 1   # olRecursWeekly
    monthly  = 2   # olRecursMonthly
    monthNth = 3   # olRecursMonthNth
    yearly   = 5   # olRecursYearly
    yearNth  = 6   # olRecursYearNth
}
```

### OL_CATEGORY_COLOR (OlCategoryColor — subset)
```powershell
$script:OL_CATEGORY_COLOR = @{
    none      = 0
    red       = 1
    orange    = 2
    peach     = 3
    yellow    = 4
    green     = 5
    teal      = 6
    olive     = 7
    blue      = 8
    purple    = 9
    maroon    = 10
    steel     = 11
    darkSteel = 12
    gray      = 13
    darkGray  = 14
    black     = 15
    darkRed   = 16
    darkOrange= 17
    darkPeach = 18
    darkYellow= 19
    darkGreen = 20
    darkTeal  = 21
    darkOlive = 22
    darkBlue  = 23
    darkPurple= 24
    darkMaroon= 25
}
```

### OL_OBJECT_CLASS (subset — for item type detection)
```powershell
$script:OL_OBJECT_CLASS = @{
    mailItem        = 43
    appointmentItem = 26
    contactItem     = 40
    taskItem        = 48
    journalItem     = 42
    noteItem        = 44
    postItem        = 45
    distListItem    = 69
    meetingItem     = 53
    reportItem      = 46
}
```

---

## Session Management

### Connection Flow
```
Connect-OutlookSession
  ├── Test-OutlookAlive ($script:OutlookSession.App)
  │   └── try { $app.Version } catch { $false }
  ├── If alive → return existing $script:OutlookSession.App
  ├── If dead/null:
  │   ├── Try: [Marshal]::GetActiveObject('Outlook.Application')
  │   ├── Catch: New-Object -ComObject Outlook.Application
  │   ├── $script:OutlookSession.App = $app
  │   ├── $script:OutlookSession.Namespace = $app.GetNamespace('MAPI')
  │   └── return $app
  └── End
```

### Cleanup (Module Remove)
```powershell
$ExecutionContext.SessionState.Module.OnRemove += {
    if ($null -ne $script:OutlookSession.App) {
        try {
            # DO NOT call .Quit() — would close user's Outlook!
            if ($null -ne $script:OutlookSession.Namespace) {
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:OutlookSession.Namespace) | Out-Null
            }
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:OutlookSession.App) | Out-Null
        } catch { }
        $script:OutlookSession.App = $null
        $script:OutlookSession.Namespace = $null
    }
}
```

---

## Function Inventory

### ApplicationOps.ps1 (3 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookApplicationInfo` | Version, name, default profile, current user | No |
| `Get-OutlookTip` | Return usage tip for agents | No |
| `Close-OutlookSession` | Release COM references (NOT Quit) | Yes |

### AccountOps.ps1 (4 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookAccount` | List all configured accounts | No |
| `Get-OutlookDefaultAccount` | Get default send/receive account | No |
| `Get-OutlookStore` | List data stores (PST/OST/Exchange) | No |
| `Get-OutlookCurrentUser` | Get current MAPI user info | No |

### FolderOps.ps1 (8 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookDefaultFolder` | Get a default folder by type name | No |
| `Get-OutlookFolder` | Get folder by path string | No |
| `Get-OutlookFolderList` | List subfolders of a folder | No |
| `Get-OutlookFolderInfo` | Get folder metadata (count, unread, type) | No |
| `New-OutlookFolder` | Create subfolder | Yes |
| `Rename-OutlookFolder` | Rename a folder | Yes |
| `Remove-OutlookFolder` | Delete a folder | Yes |
| `Move-OutlookFolder` | Move a folder to another parent | Yes |

### MailOps.ps1 (14 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookMail` | List mail items with optional filter, date range, MaxItems | No |
| `Get-OutlookMailItem` | Get single mail by EntryID | No |
| `New-OutlookMailDraft` | Create draft mail (no send) | Yes |
| `Send-OutlookMail` | Create and send mail | Yes |
| `Send-OutlookMailDraft` | Send existing draft | Yes |
| `Reply-OutlookMail` | Reply to a mail item | Yes |
| `Reply-OutlookMailAll` | Reply All to a mail item | Yes |
| `Forward-OutlookMail` | Forward a mail item | Yes |
| `Move-OutlookMail` | Move mail to another folder | Yes |
| `Copy-OutlookMail` | Copy mail to another folder | Yes |
| `Remove-OutlookMail` | Delete a mail item | Yes |
| `Set-OutlookMailRead` | Mark as read or unread | Yes |
| `Set-OutlookMailFlag` | Set/clear follow-up flag | Yes |
| `Set-OutlookMailImportance` | Set importance level | Yes |

### CalendarOps.ps1 (10 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookAppointment` | List appointments in date range | No |
| `Get-OutlookAppointmentItem` | Get single appointment by EntryID | No |
| `New-OutlookAppointment` | Create appointment (no attendees) | Yes |
| `New-OutlookMeeting` | Create meeting with attendees + send invite | Yes |
| `Set-OutlookAppointment` | Update appointment properties | Yes |
| `Remove-OutlookAppointment` | Delete appointment | Yes |
| `Send-OutlookMeetingResponse` | Accept/Decline/Tentative a meeting | Yes |
| `Get-OutlookFreeBusy` | Get free/busy string for a recipient | No |
| `Get-OutlookRecurrence` | Get recurrence pattern of an appointment | No |
| `Set-OutlookRecurrence` | Set recurrence pattern | Yes |

### ContactOps.ps1 (8 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookContact` | List contacts with optional filter | No |
| `Get-OutlookContactItem` | Get single contact by EntryID | No |
| `New-OutlookContact` | Create contact | Yes |
| `Set-OutlookContact` | Update contact properties | Yes |
| `Remove-OutlookContact` | Delete contact | Yes |
| `Find-OutlookContact` | Search contacts by name or email | No |
| `Get-OutlookDistributionList` | Get distribution list members | No |
| `New-OutlookDistributionList` | Create distribution list | Yes |

### TaskOps.ps1 (7 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookTask` | List tasks with optional filter | No |
| `Get-OutlookTaskItem` | Get single task by EntryID | No |
| `New-OutlookTask` | Create task | Yes |
| `Set-OutlookTask` | Update task properties | Yes |
| `Complete-OutlookTask` | Mark task complete | Yes |
| `Remove-OutlookTask` | Delete task | Yes |
| `Set-OutlookTaskReminder` | Set/clear task reminder | Yes |

### AttachmentOps.ps1 (5 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookAttachment` | List attachments on an item | No |
| `Save-OutlookAttachment` | Save single attachment to disk | Yes |
| `Save-OutlookAllAttachments` | Save all attachments to a folder | Yes |
| `Add-OutlookAttachment` | Add file attachment to a draft item | Yes |
| `Remove-OutlookAttachment` | Remove attachment from a draft | Yes |

### CategoryOps.ps1 (5 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookCategory` | List all master categories | No |
| `New-OutlookCategory` | Create master category | Yes |
| `Remove-OutlookCategory` | Delete master category | Yes |
| `Set-OutlookItemCategory` | Set categories on an item | Yes |
| `Get-OutlookCategoryColor` | List available category color names | No |

### SearchOps.ps1 (4 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Find-OutlookItem` | Search folder items with DASL filter | No |
| `Find-OutlookMailBySubject` | Convenience: search by subject substring | No |
| `Find-OutlookMailBySender` | Convenience: search by sender address | No |
| `Find-OutlookMailByDate` | Convenience: search by date range | No |

### ExportOps.ps1 (5 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Export-OutlookItem` | Save item as MSG/HTML/TXT/RTF | Yes |
| `Export-OutlookCalendar` | Export appointments to ICS | Yes |
| `Export-OutlookContacts` | Export contacts to VCF | Yes |
| `Export-OutlookFolderItems` | Batch export folder contents | Yes |
| `Export-OutlookHighConfidenceActionItems` | Export high-confidence personal action items to markdown | Yes |

### RuleOps.ps1 (5 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookRule` | List all rules | No |
| `New-OutlookRule` | Create a mail rule | Yes |
| `Remove-OutlookRule` | Delete a rule | Yes |
| `Set-OutlookRuleEnabled` | Enable or disable a rule | Yes |
| `Invoke-OutlookRules` | Execute rules on a folder | Yes |

### MetadataOps.ps1 (4 functions)
| Function | Description | State-Changing |
|----------|-------------|----------------|
| `Get-OutlookItemProperty` | Get extended properties of any item | No |
| `Set-OutlookItemUserProperty` | Set a user-defined property on an item | Yes |
| `Get-OutlookConversation` | Get conversation thread items | No |
| `Get-OutlookMessageHeader` | Get internet message headers | No |

---

## Total Function Count

| Category | Count |
|----------|-------|
| ApplicationOps | 3 |
| AccountOps | 4 |
| FolderOps | 8 |
| MailOps | 14 |
| CalendarOps | 10 |
| ContactOps | 8 |
| TaskOps | 7 |
| AttachmentOps | 5 |
| CategoryOps | 5 |
| SearchOps | 4 |
| ExportOps | 5 |
| RuleOps | 5 |
| MetadataOps | 4 |
| **TOTAL** | **82** |

---

## DASL Filter Reference

DASL (DAV Searching and Locating) filters are used by `Items.Restrict()` and `Items.Find()`.

### Property Schemas
```
urn:schemas:httpmail:subject          — Subject
urn:schemas:httpmail:fromemail        — Sender email
urn:schemas:httpmail:datereceived     — Received date
urn:schemas:httpmail:read             — Read status (0/1)
urn:schemas:httpmail:importance       — Importance (0/1/2)
http://schemas.microsoft.com/mapi/proptag/0x0E080003 — Message size
```

### Outlook-namespace properties (simpler syntax)
```
[Subject] = 'text'
[SenderEmailAddress] = 'user@domain.com'
[ReceivedTime] > '2025-01-01'
[Importance] = 2
[UnRead] = True
[Categories] = 'Red Category'
```

### Example Filters
```powershell
# Unread emails
"@SQL=""urn:schemas:httpmail:read"" = 0"

# Subject contains (Jet/DASL syntax)
"[Subject] = 'Meeting Notes'"

# Date range (Jet syntax)
"[ReceivedTime] >= '01/01/2025' AND [ReceivedTime] <= '12/31/2025'"

# Calendar items in range (Jet syntax)
"[Start] >= '05/01/2025' AND [End] <= '05/31/2025'"
```

### Build-DASLFilter Helper
The `Private/Utilities.ps1` includes `Build-DASLFilter` to construct filters safely:
```powershell
Build-DASLFilter -Property 'Subject' -Value 'Meeting' -Operator 'contains'
Build-DASLFilter -Property 'ReceivedTime' -After '2025-01-01' -Before '2025-12-31'
Build-DASLFilter -Property 'UnRead' -Value $true
```

---

## Security: Object Model Guard

### Affected Operations
- Reading `SenderEmailAddress`, `SenderName` on received items
- Accessing `Recipients` collection
- Calling `.Send()` on `MailItem`
- Accessing address-book entries

### Mitigation (Document in README)
1. Open Outlook → File → Options → Trust Center → Trust Center Settings
2. Under "Programmatic Access":
   - Select "Never warn me about suspicious activity"
   - OR: Ensure a recognized antivirus is installed (auto-suppresses prompts)
3. Group Policy can enforce this setting in enterprise environments

---

## References
- [Outlook VBA Reference](https://learn.microsoft.com/office/vba/api/overview/outlook)
- [Outlook Object Model Overview](https://learn.microsoft.com/visualstudio/vsto/outlook-object-model-overview)
- [Outlook Enumerations](https://learn.microsoft.com/office/vba/api/outlook)
- [OlDefaultFolders](https://learn.microsoft.com/office/vba/api/outlook.oldefaultfolders)
- [MailItem Object](https://learn.microsoft.com/office/vba/api/outlook.mailitem)
- [AppointmentItem Object](https://learn.microsoft.com/office/vba/api/outlook.appointmentitem)
- [ContactItem Object](https://learn.microsoft.com/office/vba/api/outlook.contactitem)
- [TaskItem Object](https://learn.microsoft.com/office/vba/api/outlook.taskitem)
