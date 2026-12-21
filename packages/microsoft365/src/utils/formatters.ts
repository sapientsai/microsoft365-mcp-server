import { formatBytes } from "@sapientsai/ms-graph-core"
import { Option } from "functype"

import type {
  GraphAttachment,
  GraphBucket,
  GraphCalendar,
  GraphCallTranscript,
  GraphChannel,
  GraphChannelMessage,
  GraphChat,
  GraphChatMessage,
  GraphContact,
  GraphDriveItem,
  GraphEvent,
  GraphGroup,
  GraphLinkedResource,
  GraphMailFolder,
  GraphMeetingTimeSuggestion,
  GraphMeetingTimeSuggestionsResult,
  GraphMessage,
  GraphNotebook,
  GraphPage,
  GraphPlan,
  GraphPlannerTask,
  GraphSection,
  GraphTodoList,
  GraphTodoTask,
  GraphUser,
} from "../types"
import { displayableLinkUrl } from "./link-url"
import { linkedMessageId } from "./outlook-link"
import { describeRecurrence } from "./recurrence"
import { extensionFields, type ExtensionValue, findExtension } from "./todo-extension"

// Mail
// The fields formatMessageSummary reads. list_messages $selects exactly these, so a field read here
// but missing from this list prints blank rather than failing — change the two together.
export const MESSAGE_SUMMARY_FIELDS = [
  "id",
  "subject",
  "from",
  "receivedDateTime",
  "isRead",
  "hasAttachments",
  "importance",
  "internetMessageId",
  "bodyPreview",
] as const

export type MessageSummaryOptions = { readonly preview?: boolean }

// Name and address both, when both exist: callers match senders by address, and a display name
// alone ("Jane") cannot be matched reliably. Angle brackets are stripped from the name so the
// only <...> in the sender is the address: "Jane <Sales>" would otherwise parse as address "Sales".
const formatSender = (msg: GraphMessage): string => {
  const name = msg.from?.emailAddress.name?.replace(/[<>]/g, "").trim()
  const address = msg.from?.emailAddress.address
  if (name && address && name !== address) return `${name} <${address}>`
  return address ?? name ?? "Unknown"
}

export const formatMessageSummary = (msg: GraphMessage, options: MessageSummaryOptions = {}): string => {
  const read = msg.isRead ? "" : " [Unread]"
  const attachments = msg.hasAttachments ? " [Attachments]" : ""
  // Only "high" is flagged: Graph marks nearly all mail "normal", so a flag for that is noise.
  const importance = msg.importance?.toLowerCase() === "high" ? " [High importance]" : ""
  // internetMessageId is the RFC 5322 Message-ID, the same in every mailbox that holds the message,
  // unlike the Graph ID. It already carries its angle brackets. It goes BEFORE "(ID: ...)": callers
  // parse the Graph ID as the line's last element, and Graph returns a Message-ID for nearly all mail.
  const messageId = Option(msg.internetMessageId)
    .map((id) => ` (Message-ID: ${id})`)
    .getOrElse(() => "")
  const preview = options.preview
    ? Option(msg.bodyPreview?.replace(/\s+/g, " ").trim())
        .filter((text) => text.length > 0)
        .map((text) => `\n  > ${text}`)
        .getOrElse(() => "")
    : ""
  return `- **${msg.subject ?? "(No Subject)"}** from ${formatSender(msg)} (${msg.receivedDateTime ?? ""})${read}${attachments}${importance}${messageId} (ID: ${msg.id})${preview}`
}

const REFERENCE_ATTACHMENT = "#microsoft.graph.referenceAttachment"
const ITEM_ATTACHMENT = "#microsoft.graph.itemAttachment"

// The read_document path is included per attachment on purpose: it is the only way to get at the
// content, and deriving it by hand is easy to get wrong (the trailing /$value is required).
//
// It is only emitted for attachments that actually have bytes in the mailbox. read_document reads
// the /$value stream, which only a fileAttachment serves. A referenceAttachment is a OneDrive or
// Dropbox link and stores nothing; an itemAttachment is an embedded Outlook item, reachable as MIME
// but not as a document. Printing the path for either promises content that endpoint cannot return,
// and a caller that follows it gets an opaque failure instead of "there is nothing here to read".
//
// Graph returns @odata.type on every attachment whether or not it is $select-ed, so this costs
// nothing extra. An unrecognised type still gets the path — better to offer a read that might work
// than to hide a file attachment behind a type name we have not seen before.
export const formatAttachmentSummary = (messageId: string, att: GraphAttachment, prefix: string = "/me"): string => {
  const inline = att.isInline ? " [inline]" : ""
  const type = att.contentType ?? "unknown type"
  const size = Option(att.size)
    .map(formatBytes)
    .fold(
      () => "unknown size",
      (v) => v,
    )
  const header = `- **${att.name ?? "(unnamed)"}** (${type}, ${size})${inline}`

  switch (att["@odata.type"]) {
    case REFERENCE_ATTACHMENT:
      return `${header}\n  cloud link — no file is stored in the mailbox, so read_document cannot fetch it`
    case ITEM_ATTACHMENT:
      return `${header}\n  embedded Outlook item — not readable with read_document`
    default:
      return `${header}\n  read_document path: ${prefix}/messages/${messageId}/attachments/${att.id}/$value`
  }
}

// The prefix is the mailbox the message lives in. A path printed under /me for a message in
// another mailbox would send read_document to the caller's own mailbox, where that ID is missing.
export const formatAttachmentList = (
  messageId: string,
  attachments: ReadonlyArray<GraphAttachment>,
  prefix: string = "/me",
): string =>
  attachments.length === 0
    ? "No attachments found."
    : `# Attachments\n\n${attachments.map((a) => formatAttachmentSummary(messageId, a, prefix)).join("\n")}`

export const formatMessageList = (
  messages: ReadonlyArray<GraphMessage>,
  options: MessageSummaryOptions = {},
): string =>
  messages.length === 0
    ? "No messages found."
    : `# Messages\n\n${messages.map((msg) => formatMessageSummary(msg, options)).join("\n")}`

export const formatMailFolderSummary = (folder: GraphMailFolder): string => {
  const counts = `${folder.totalItemCount ?? 0} items, ${folder.unreadItemCount ?? 0} unread`
  // Graph's /me/mailFolders returns immediate children of the root only, so a folder's own
  // subfolders are absent from this listing. Printing the count is what makes them discoverable —
  // otherwise a caller sees "Inbox" and has no way to learn that Inbox/Clients exists at all.
  const children = (folder.childFolderCount ?? 0) > 0 ? `, ${folder.childFolderCount} subfolders` : ""
  return `- **${folder.displayName ?? "(Unnamed)"}** (${counts}${children}) (ID: ${folder.id})`
}

export const formatMailFolderList = (folders: ReadonlyArray<GraphMailFolder>): string =>
  folders.length === 0
    ? "No mail folders found."
    : `# Mail Folders\n\n${folders.map(formatMailFolderSummary).join("\n")}\n\n` +
      `Top-level folders only. A folder showing subfolders has children that are not listed here; ` +
      `reach them with graph_query on /me/mailFolders/{id}/childFolders, then pass the subfolder's ` +
      `ID to move_message.`

export const formatMessageDetail = (msg: GraphMessage): string => {
  const from = Option(msg.from?.emailAddress)
    .map((e) => `${e.name ?? ""} <${e.address ?? ""}>`)
    .fold(
      () => "Unknown",
      (v) => v,
    )

  const to = Option(msg.toRecipients)
    .map((recipients) =>
      recipients.map((r) => `${r.emailAddress.name ?? ""} <${r.emailAddress.address ?? ""}>`.trim()).join(", "),
    )
    .fold(
      () => "",
      (v) => v,
    )

  const body = Option(msg.body?.content).fold(
    () => msg.bodyPreview ?? "",
    (v) => v,
  )

  return `# ${msg.subject ?? "(No Subject)"}

## Details
- ID: ${msg.id}
- From: ${from}
- To: ${to}
- Date: ${msg.receivedDateTime ?? ""}
- Read: ${msg.isRead ? "Yes" : "No"}
- Importance: ${msg.importance ?? "normal"}
- Has Attachments: ${msg.hasAttachments ? "Yes" : "No"}${categoriesLine(msg.categories)}

## Body
${body}`
}

// Category names are the mailbox owner's own, but a shared category list can carry anyone's, so
// each is kept to one line. A message with none gets no line.
const categoriesLine = (categories: ReadonlyArray<string> | undefined): string =>
  categories === undefined || categories.length === 0
    ? ""
    : `\n- Categories: ${categories.map((name) => name.replace(/[\r\n]+/g, " ").slice(0, 120)).join(", ")}`

// Calendar
// Another user picks the name of a calendar they share with you, and their own display address,
// so neither may break onto a line of its own.
const calendarText = (value: string): string => value.replace(/[\r\n]+/g, " ").slice(0, 120)

export const formatCalendarSummary = (calendar: GraphCalendar): string => {
  const flags = [calendar.isDefaultCalendar ? "default" : undefined, calendar.canEdit ? undefined : "read-only"]
    .filter(Boolean)
    .join(", ")
  const owner = Option(calendar.owner?.address).fold(
    () => "",
    (address) => ` — owner ${calendarText(address)}`,
  )
  return `- **${calendarText(calendar.name ?? "(Unnamed)")}**${flags ? ` [${flags}]` : ""}${owner} (ID: ${calendar.id})`
}

export const formatCalendarList = (calendars: ReadonlyArray<GraphCalendar>): string =>
  calendars.length === 0 ? "No calendars found." : `# Calendars\n\n${calendars.map(formatCalendarSummary).join("\n")}`

// Graph writes "2026-11-09T14:30:00.0000000"; a person reads "2026-11-09 14:30".
const eventClock = (dateTime: string): string =>
  dateTime
    .replace(/\.\d+$/, "")
    .replace("T", " ")
    .slice(0, 16)

const dayBefore = (date: string): string => {
  const d = new Date(`${date}T00:00:00Z`)
  if (Number.isNaN(d.getTime())) return date
  d.setUTCDate(d.getUTCDate() - 1)
  return d.toISOString().slice(0, 10)
}

const atMidnight = (dateTime: string | undefined): boolean =>
  dateTime !== undefined && /T00:00(?::00(?:\.0+)?)?$/.test(dateTime)

// Graph pins an all-day event to midnight in the zone it was set in. Shown in that zone, its times
// are midnights and its days can be read off them; shown in another, they aren't, and a day read off
// them could be a day out, so the times are printed instead.
const alignedAllDay = (event: GraphEvent): boolean =>
  event.isAllDay === true && atMidnight(event.start?.dateTime) && atMidnight(event.end?.dateTime ?? "T00:00")

/**
 * When an event happens, always with its zone, so a UTC time never passes for a local one. An all-day
 * event shows its days: Graph ends it at the midnight after its last day.
 */
export const eventWhen = (event: GraphEvent): string => {
  const start = event.start?.dateTime
  if (start === undefined) return ""
  const end = event.end?.dateTime
  if (alignedAllDay(event)) {
    const first = start.slice(0, 10)
    const last = end === undefined ? first : dayBefore(end.slice(0, 10))
    return last > first ? `${first} to ${last}, all day` : `${first}, all day`
  }
  const zone = calendarText(event.start?.timeZone ?? "")
  const from = eventClock(start)
  const to = end === undefined ? "" : eventClock(end)
  const span = to === "" ? from : to.slice(0, 10) === from.slice(0, 10) ? `${from}–${to.slice(11)}` : `${from} – ${to}`
  const zoned = zone === "" ? span : `${span} ${zone}`
  return event.isAllDay ? `${zoned}, all day` : zoned
}

// Graph names a zone either way, America/New_York or Eastern Standard Time, so one zone can arrive under
// two names. These are CLDR's main Windows-to-IANA pairs for the zones most events are set in; a pair
// not listed only costs a "set in" note naming the same zone.
const WINDOWS_ZONES: Readonly<Record<string, string>> = {
  utc: "etc/utc",
  "eastern standard time": "america/new_york",
  "central standard time": "america/chicago",
  "mountain standard time": "america/denver",
  "pacific standard time": "america/los_angeles",
  "gmt standard time": "europe/london",
  "w. europe standard time": "europe/berlin",
  "romance standard time": "europe/paris",
  "india standard time": "asia/kolkata",
  "aus eastern standard time": "australia/sydney",
  "w. australia standard time": "australia/perth",
}
const UTC_NAMES = new Set(["utc", "etc/utc", "gmt", "etc/gmt", "tzone://microsoft/utc"])

const canonicalZone = (zone: string): string => {
  const lower = zone.trim().toLowerCase()
  return UTC_NAMES.has(lower) ? "etc/utc" : (WINDOWS_ZONES[lower] ?? lower)
}

// The zone the organizer set the event in, when it isn't the zone the times are shown in.
const setInZone = (event: GraphEvent): string | undefined => {
  const original = event.originalStartTimeZone
  if (original === undefined || original.trim() === "" || alignedAllDay(event)) return undefined
  if (canonicalZone(original) === canonicalZone(event.start?.timeZone ?? "")) return undefined
  return calendarText(original)
}

export const formatEventSummary = (event: GraphEvent): string => {
  const location = Option(event.location?.displayName)
    .map((loc) => ` @ ${loc}`)
    .fold(
      () => "",
      (v) => v,
    )
  const cancelled = event.isCancelled ? " [Cancelled]" : ""
  const setIn = Option(setInZone(event)).fold(
    () => "",
    (zone) => `; set in ${zone}`,
  )
  return `- **${event.subject ?? "(No Subject)"}** (${eventWhen(event)}${setIn})${location}${cancelled} (ID: ${event.id})`
}

export const formatEventList = (events: ReadonlyArray<GraphEvent>): string =>
  events.length === 0 ? "No events found." : `# Events\n\n${events.map(formatEventSummary).join("\n")}`

const reminderLine = (event: GraphEvent): string =>
  event.isReminderOn === undefined
    ? ""
    : `\n- Reminder: ${event.isReminderOn ? `${event.reminderMinutesBeforeStart ?? "?"} minutes before` : "Off"}`

export const formatEventDetail = (event: GraphEvent, options: { readonly body?: boolean } = {}): string => {
  const organizer = Option(event.organizer?.emailAddress)
    .map((e) => `${e.name ?? ""} <${e.address ?? ""}>`)
    .fold(
      () => "Unknown",
      (v) => v,
    )

  const attendees = Option(event.attendees)
    .map((atts) =>
      atts
        .map((a) => {
          const name = `${a.emailAddress.name ?? ""} <${a.emailAddress.address ?? ""}>`
          const status = Option(a.status?.response).fold(
            () => "",
            (r) => ` (${r})`,
          )
          return `  - ${name}${status}`
        })
        .join("\n"),
    )
    .fold(
      () => "None",
      (v) => v,
    )

  const meetingUrl = Option(event.onlineMeeting?.joinUrl)
    .map((url) => `\n- Meeting URL: ${url}`)
    .fold(
      () => "",
      (v) => v,
    )

  // A write's reply leaves the body out: the caller has just written it, and Graph answers a create or
  // update with the body in Exchange's HTML, however it was sent.
  const body =
    options.body === false
      ? ""
      : `\n\n## Body\n${Option(event.body?.content).fold(
          () => "",
          (v) => v,
        )}`
  const setIn = Option(setInZone(event)).fold(
    () => "",
    (zone) => `\n- Set in: ${zone}`,
  )

  return `# ${event.subject ?? "(No Subject)"}

## Details
- ID: ${event.id}
- When: ${eventWhen(event)}${setIn}
- Location: ${event.location?.displayName ?? "None"}
- Organizer: ${organizer}
- All Day: ${event.isAllDay ? "Yes" : "No"}
- Cancelled: ${event.isCancelled ? "Yes" : "No"}${reminderLine(event)}${meetingUrl}

## Attendees
${attendees}${body}`
}

const formatMeetingTimeSuggestion = (suggestion: GraphMeetingTimeSuggestion): string => {
  const slot = suggestion.meetingTimeSlot
  const start = slot?.start?.dateTime ?? ""
  const end = slot?.end?.dateTime ?? ""
  const confidence = Option(suggestion.confidence)
    .map((c) => ` — ${c}% confidence`)
    .fold(
      () => "",
      (v) => v,
    )
  const organizer = Option(suggestion.organizerAvailability)
    .map((a) => `\n  - Organizer: ${a}`)
    .fold(
      () => "",
      (v) => v,
    )
  // Pass each attendee's availability through, including "unknown" (external/cross-tenant
  // attendees Graph can't see free/busy on) — the slot is still bookable.
  const attendees = Option(suggestion.attendeeAvailability)
    .map((list) =>
      list
        .map((a) => `\n  - ${a.attendee?.emailAddress?.address ?? "unknown"}: ${a.availability ?? "unknown"}`)
        .join(""),
    )
    .fold(
      () => "",
      (v) => v,
    )
  return `- **${start} → ${end}**${confidence}${organizer}${attendees}`
}

export const formatMeetingTimeSuggestions = (result: GraphMeetingTimeSuggestionsResult): string => {
  const suggestions = result.meetingTimeSuggestions ?? []
  if (suggestions.length === 0) {
    // Surface emptySuggestionsReason (e.g. AttendeesUnavailable) so callers know WHY nothing
    // came back rather than getting a silent empty list.
    const reason = Option(result.emptySuggestionsReason)
      .filter((r) => r.trim() !== "")
      .map((r) => ` (reason: ${r})`)
      .fold(
        () => "",
        (v) => v,
      )
    return `No common availability found.${reason}`
  }
  return `# Meeting Time Suggestions\n\n${suggestions.map(formatMeetingTimeSuggestion).join("\n")}`
}

// Contacts
// Graph sends "" rather than omitting an unset contact field, so ?? alone renders a nameless contact as
// "****" and a missing company as a dangling " - ".
const nonBlank = (value: string | undefined): string | undefined => (value?.trim() ? value : undefined)

export const formatContactSummary = (contact: GraphContact): string => {
  const email = Option(nonBlank(contact.emailAddresses?.[0]?.address))
    .map((e) => ` <${e}>`)
    .fold(
      () => "",
      (v) => v,
    )
  const company = Option(nonBlank(contact.companyName))
    .map((c) => ` - ${c}`)
    .fold(
      () => "",
      (v) => v,
    )
  return `- **${nonBlank(contact.displayName) ?? "(no name)"}**${email}${company} (ID: ${contact.id})`
}

export const formatContactList = (contacts: ReadonlyArray<GraphContact>): string =>
  contacts.length === 0 ? "No contacts found." : `# Contacts\n\n${contacts.map(formatContactSummary).join("\n")}`

// Graph stores a birthday as a timestamp at 11:59 UTC on the day (1974-07-22T11:59:00Z), which keeps
// the date the same in every zone. The date is what a person means, so that is what is printed.
const contactBirthday = (birthday: string | undefined): string => {
  if (birthday === undefined) return ""
  const date = /^(\d{4}-\d{2}-\d{2})T11:59:00(?:\.0+)?Z$/.exec(birthday)?.[1]
  return date ?? birthday
}

export const formatContactDetail = (contact: GraphContact): string => {
  const emails = Option(contact.emailAddresses)
    .map((addrs) => addrs.map((e) => `  - ${e.address ?? ""}`).join("\n"))
    .fold(
      () => "None",
      (v) => v,
    )

  const phones =
    [
      ...(contact.businessPhones ?? []).map((p) => `  - Business: ${p}`),
      ...(contact.homePhones ?? []).map((p) => `  - Home: ${p}`),
      ...Option(contact.mobilePhone)
        .map((p) => `  - Mobile: ${p}`)
        .fold(
          () => [] as string[],
          (v) => [v],
        ),
    ].join("\n") || "None"

  return `# ${contact.displayName ?? "Unknown"}

## Details
- ID: ${contact.id}
- First Name: ${contact.givenName ?? ""}
- Last Name: ${contact.surname ?? ""}
- Company: ${contact.companyName ?? ""}
- Job Title: ${contact.jobTitle ?? ""}
- Categories: ${(contact.categories ?? []).join(", ")}
- Birthday: ${contactBirthday(contact.birthday)}

## Email Addresses
${emails}

## Phone Numbers
${phones}${contact.personalNotes ? `\n\n## Notes\n${contact.personalNotes}` : ""}`
}

// Files

// Graph percent-encodes parentReference.path ("/drive/root:/Client%20Files"). Decode it once here
// so callers can match folder names directly and never need to decode again. A malformed escape
// would make decodeURIComponent throw, so print such a path as Graph sent it.
const decodeDrivePath = (path: string): string => {
  try {
    return decodeURIComponent(path)
  } catch {
    return path
  }
}

// Search results carry no real count or size for a folder: Graph's search returns `folder: {}` and a
// zero size, so "Folder (0 items) (0 B)" claimed an empty folder. Callers that list from search pass
// fromSearch, which drops a missing or zero count and a zero size but keeps a real value if search
// ever returns one. list_drive_items and get_drive_item keep printing what Graph reports.
export type DriveItemSummaryOptions = { readonly fromSearch?: boolean }

export const formatDriveItemSummary = (item: GraphDriveItem, options: DriveItemSummaryOptions = {}): string => {
  const searchFolder = options.fromSearch === true && item.folder !== undefined
  const childCount = item.folder?.childCount ?? 0
  const type = item.folder
    ? searchFolder && childCount === 0
      ? "Folder"
      : `Folder (${childCount} items)`
    : (item.file?.mimeType ?? "File")
  const size = Option(searchFolder && !item.size ? undefined : item.size)
    .map((s) => ` (${formatBytes(s)})`)
    .fold(
      () => "",
      (v) => v,
    )
  // Graph's /search returns parentReference without `path`; the parent ID still lets a caller
  // resolve the folder, so fall back to it rather than print nothing.
  const parent = Option(item.parentReference?.path)
    .map((path) => ` - in ${decodeDrivePath(path)}`)
    .orElse(() => Option(item.parentReference?.id).map((id) => ` - parent ID: ${id}`))
    .getOrElse(() => "")
  const modified = Option(item.lastModifiedDateTime)
    .map((date) => ` - modified ${date}`)
    .getOrElse(() => "")
  const eTag = Option(item.eTag)
    .map((tag) => ` - eTag ${tag}`)
    .getOrElse(() => "")
  return `- **${item.name ?? "Untitled"}** (ID: ${item.id}) - ${type}${size}${parent}${modified}${eTag}`
}

export const formatDriveItemList = (
  items: ReadonlyArray<GraphDriveItem>,
  options: DriveItemSummaryOptions = {},
): string =>
  items.length === 0
    ? "No files found."
    : `# Files\n\n${items.map((item) => formatDriveItemSummary(item, options)).join("\n")}`

/**
 * The pre-authenticated download URL carries its own token: anyone holding it can fetch the file
 * without signing in until it expires. Only download_file, whose job is to hand it over, asks for
 * it. Every other tool (reads and writes alike) leaves it out of its output and so out of the
 * transcript.
 */
export type DriveItemDetailOptions = { readonly includeDownloadUrl?: boolean }

export const formatDriveItemDetail = (item: GraphDriveItem, options: DriveItemDetailOptions = {}): string => {
  const downloadUrl = Option(item["@microsoft.graph.downloadUrl"])
    .filter(() => options.includeDownloadUrl === true)
    .map((url) => `\n- Download URL: ${url}`)
    .getOrElse(() => "")
  const parentLines = [
    Option(item.parentReference?.path).map((path) => `\n- Parent Path: ${decodeDrivePath(path)}`),
    Option(item.parentReference?.id).map((id) => `\n- Parent ID: ${id}`),
    Option(item.parentReference?.driveId).map((id) => `\n- Drive ID: ${id}`),
  ]
    .map((line) => line.getOrElse(() => ""))
    .join("")
  // The value a conditional upload (if_match) takes, so a read-modify-write can't silently overwrite.
  const eTagLine = Option(item.eTag)
    .map((tag) => `\n- eTag: ${tag}`)
    .getOrElse(() => "")

  return `# ${item.name ?? "Untitled"}

## Details
- ID: ${item.id}${parentLines}${eTagLine}
- Type: ${item.folder ? "Folder" : "File"}
- Size: ${formatBytes(item.size ?? 0)}
- MIME Type: ${item.file?.mimeType ?? "N/A"}
- Last Modified: ${item.lastModifiedDateTime ?? ""}
- Modified By: ${item.lastModifiedBy?.user?.displayName ?? "Unknown"}
- Web URL: ${item.webUrl ?? ""}${downloadUrl}`
}

// Teams
export const formatTeamSummary = (team: { id: string; displayName?: string; description?: string }): string =>
  `- **${team.displayName ?? "Untitled"}** (ID: ${team.id})`

export const formatTeamList = (
  teams: ReadonlyArray<{ id: string; displayName?: string; description?: string }>,
): string => (teams.length === 0 ? "No teams found." : `# Teams\n\n${teams.map(formatTeamSummary).join("\n")}`)

export const formatChannelSummary = (channel: GraphChannel): string =>
  `- **${channel.displayName ?? "Untitled"}** (${channel.membershipType ?? "standard"}, ID: ${channel.id})`

export const formatChannelList = (channels: ReadonlyArray<GraphChannel>): string =>
  channels.length === 0 ? "No channels found." : `# Channels\n\n${channels.map(formatChannelSummary).join("\n")}`

export const formatTranscriptSummary = (transcript: GraphCallTranscript): string => {
  const organizer = transcript.meetingOrganizer?.user?.displayName ?? transcript.meetingOrganizer?.user?.id
  const when = transcript.createdDateTime ?? "unknown date"
  const organizerNote = organizer ? `, organizer: ${organizer}` : ""
  return `- **${when}**${organizerNote}\n  - transcript_id: \`${transcript.id}\`${
    transcript.meetingId ? `\n  - meeting_id: \`${transcript.meetingId}\`` : ""
  }`
}

// The ids are what get_meeting_transcript needs next, so they are printed verbatim rather than
// summarized — a truncated transcript id is useless to the caller.
export const formatTranscriptList = (transcripts: ReadonlyArray<GraphCallTranscript>): string =>
  transcripts.length === 0
    ? "No transcripts found for this meeting. Transcription must have been on during the meeting, and " +
      "the transcript can take a few minutes to appear after it ends."
    : `# Meeting transcripts (${transcripts.length})\n\n${transcripts.map(formatTranscriptSummary).join("\n")}`

export const formatChannelMessageSummary = (msg: GraphChannelMessage): string => {
  const from = Option(msg.from?.user?.displayName).fold(
    () => "Unknown",
    (v) => v,
  )
  const content = Option(msg.body?.content)
    .map((c) => c.substring(0, 100) + (c.length > 100 ? "..." : ""))
    .fold(
      () => "",
      (v) => v,
    )
  return `- **${from}** (${msg.createdDateTime ?? ""}): ${content} (ID: ${msg.id})`
}

export const formatChannelMessageList = (msgs: ReadonlyArray<GraphChannelMessage>): string =>
  msgs.length === 0 ? "No messages found." : `# Channel Messages\n\n${msgs.map(formatChannelMessageSummary).join("\n")}`

// Users
export const formatUserSummary = (user: GraphUser): string => {
  const email = Option(user.mail)
    .map((e) => ` <${e}>`)
    .fold(
      () => "",
      (v) => v,
    )
  return `- **${user.displayName ?? "Unknown"}**${email}`
}

export const formatUserList = (users: ReadonlyArray<GraphUser>): string =>
  users.length === 0 ? "No users found." : `# Users\n\n${users.map(formatUserSummary).join("\n")}`

export const formatUserDetail = (user: GraphUser): string =>
  `# ${user.displayName ?? "Unknown"}

## Details
- ID: ${user.id}
- Email: ${user.mail ?? "N/A"}
- UPN: ${user.userPrincipalName ?? "N/A"}
- Job Title: ${user.jobTitle ?? "N/A"}
- Department: ${user.department ?? "N/A"}
- Office: ${user.officeLocation ?? "N/A"}
- Mobile: ${user.mobilePhone ?? "N/A"}`

// Groups
export const formatGroupSummary = (group: GraphGroup): string =>
  `- **${group.displayName ?? "Unknown"}** (${group.mail ?? "no mail"})`

export const formatGroupList = (groups: ReadonlyArray<GraphGroup>): string =>
  groups.length === 0 ? "No groups found." : `# Groups\n\n${groups.map(formatGroupSummary).join("\n")}`

export const formatGroupDetail = (group: GraphGroup): string => {
  const types = Option(group.groupTypes)
    .map((t) => t.join(", "))
    .fold(
      () => "None",
      (v) => v,
    )

  return `# ${group.displayName ?? "Unknown"}

## Details
- ID: ${group.id}
- Mail: ${group.mail ?? "N/A"}
- Description: ${group.description ?? "N/A"}
- Group Types: ${types}
- Membership Rule: ${group.membershipRule ?? "N/A"}`
}

// Planner
export const formatPlanSummary = (plan: GraphPlan): string => `- **${plan.title ?? "Untitled"}** (ID: ${plan.id})`

export const formatPlanList = (plans: ReadonlyArray<GraphPlan>): string =>
  plans.length === 0 ? "No plans found." : `# Plans\n\n${plans.map(formatPlanSummary).join("\n")}`

export const formatBucketList = (buckets: ReadonlyArray<GraphBucket>): string =>
  buckets.length === 0
    ? "No buckets found."
    : `# Buckets\n\n${buckets.map((b) => `- **${b.name ?? "Unnamed"}** (ID: ${b.id})`).join("\n")}`

export const formatPlannerTaskSummary = (task: GraphPlannerTask): string => {
  const due = Option(task.dueDateTime)
    .map((d) => ` (Due: ${d})`)
    .fold(
      () => "",
      (v) => v,
    )
  const pct = Option(task.percentComplete).fold(
    () => "",
    (p) => ` [${p}%]`,
  )
  return `- **${task.title ?? "Untitled"}**${pct}${due} (ID: ${task.id})`
}

export const formatPlannerTaskList = (tasks: ReadonlyArray<GraphPlannerTask>): string =>
  tasks.length === 0 ? "No tasks found." : `# Planner Tasks\n\n${tasks.map(formatPlannerTaskSummary).join("\n")}`

export const formatPlannerTaskDetail = (task: GraphPlannerTask): string =>
  `# ${task.title ?? "Untitled"}

## Details
- ID: ${task.id}
- Plan ID: ${task.planId ?? "N/A"}
- Bucket ID: ${task.bucketId ?? "N/A"}
- Progress: ${task.percentComplete ?? 0}%
- Priority: ${task.priority ?? "N/A"}
- Due: ${task.dueDateTime ?? "N/A"}
- Created: ${task.createdDateTime ?? "N/A"}`

// OneNote
export const formatNotebookSummary = (nb: GraphNotebook): string => {
  const def = nb.isDefault ? " [Default]" : ""
  return `- **${nb.displayName ?? "Untitled"}**${def} (ID: ${nb.id})`
}

export const formatNotebookList = (notebooks: ReadonlyArray<GraphNotebook>): string =>
  notebooks.length === 0 ? "No notebooks found." : `# Notebooks\n\n${notebooks.map(formatNotebookSummary).join("\n")}`

export const formatSectionSummary = (section: GraphSection): string =>
  `- **${section.displayName ?? "Untitled"}** (ID: ${section.id})`

export const formatSectionList = (sections: ReadonlyArray<GraphSection>): string =>
  sections.length === 0 ? "No sections found." : `# Sections\n\n${sections.map(formatSectionSummary).join("\n")}`

export const formatPageSummary = (page: GraphPage): string =>
  `- **${page.title ?? "Untitled"}** (${page.lastModifiedDateTime ?? ""}) (ID: ${page.id})`

export const formatPageList = (pages: ReadonlyArray<GraphPage>): string =>
  pages.length === 0 ? "No pages found." : `# Pages\n\n${pages.map(formatPageSummary).join("\n")}`

// To Do
export const formatTodoListSummary = (list: GraphTodoList): string => {
  const wellKnown = Option(list.wellknownListName)
    .map((n) => ` [${n}]`)
    .fold(
      () => "",
      (v) => v,
    )
  return `- **${list.displayName ?? "Untitled"}**${wellKnown} (ID: ${list.id})`
}

export const formatTodoListList = (lists: ReadonlyArray<GraphTodoList>): string =>
  lists.length === 0 ? "No To Do lists found." : `# To Do Lists\n\n${lists.map(formatTodoListSummary).join("\n")}`

// Text inside a To Do line comes from whoever wrote the task, or for a flagged email, whoever sent
// the mail. It is kept to one line and capped, and a value inside a "(Label: …)" group also loses
// its parentheses, so it can't end the group early or forge another one.
const TODO_TITLE_MAX = 200
const TODO_VALUE_MAX = 100
// Matches EXTERNAL_ID_MAX in tools/todo-tools.ts: a caller's key must come back whole.
const TODO_EXTERNAL_ID_MAX = 200
// Graph's task ids run about 150 characters; the cap only stops a runaway value, never a real id.
const TODO_ID_MAX = 1000

// Every character a reader may treat as a line break, not only CR and LF: U+2028 and U+2029 also
// end a line for many splitters, and JavaScript's "." doesn't match them, so either one would make
// a line unparseable or forge a second one.
export const inlineText = (value: string, max: number): string =>
  value
    .replace(/[\r\n\v\f\u0085\u2028\u2029|]+/g, " ")
    .replace(/\s{2,}/g, " ")
    .trim()
    .slice(0, max)

const groupValue = (value: string, max: number = TODO_VALUE_MAX): string => inlineText(value.replace(/[()]/g, " "), max)

const linkedExternalIds = (task: GraphTodoTask): ReadonlyArray<string> =>
  (task.linkedResources ?? []).flatMap((r) => (r.externalId ? [groupValue(r.externalId, TODO_EXTERNAL_ID_MAX)] : []))

// The Graph id of each email a task links to (a flagged email's task), so a caller can match the
// task to its mail. Already checked to hold only id characters.
const linkedMessageIds = (task: GraphTodoTask): ReadonlyArray<string> =>
  (task.linkedResources ?? []).flatMap((r) => {
    const id = linkedMessageId(r)
    return id === undefined ? [] : [id]
  })

// An extension's fields as one line of JSON. String values are one-lined first: JSON.stringify
// escapes CR and LF but leaves U+2028 and U+2029 as they are.
const EXTENSION_VALUE_MAX = 500

export const extensionJson = (fields: Readonly<Record<string, ExtensionValue>>): string =>
  JSON.stringify(
    Object.fromEntries(
      Object.entries(fields).map(([k, v]) => [k, typeof v === "string" ? inlineText(v, EXTENSION_VALUE_MAX) : v]),
    ),
  )

const taskExtension = (task: GraphTodoTask, name: string | undefined): string | undefined => {
  if (name === undefined) return undefined
  const extension = findExtension(task.extensions, name)
  return extension === undefined ? undefined : extensionJson(extensionFields(extension))
}

const IMPORTANCE_LABELS: Readonly<Record<string, string>> = { high: "High importance", low: "Low importance" }

/**
 * One task as one line, in the fixed order automated callers parse (test/plugin-contract.spec.ts):
 *
 *   - **<title>** [<status>] [<High|Low> importance] (Due: …) (Repeats: …) (Completed: <dateTime> <timeZone>)
 *     (Modified: …) (Categories: a, b) (Link: <externalId>) (Mail: <message id>) (Ext: <JSON>) (ID: <id>)
 *
 * A part Graph didn't return is left out rather than filled in, because a caller reads every value
 * on the line as Graph's. Importance shows only when it isn't normal, labelled as mail lines label it,
 * so it can't be mistaken for a status. Graph's own values go through the same cleaning as the
 * person's, so an unexpected one can't end a "(Label: …)" group early either.
 */
export const formatTodoTaskSummary = (task: GraphTodoTask, extensionName?: string): string => {
  const extension = taskExtension(task, extensionName)
  const completed = task.completedDateTime?.dateTime
  const completedZone = task.completedDateTime?.timeZone ? ` ${task.completedDateTime.timeZone}` : ""
  const categories = (task.categories ?? []).map((c) => groupValue(c)).filter((c) => c !== "")
  const links = linkedExternalIds(task)
  const mail = linkedMessageIds(task)
  return [
    `- **${inlineText(task.title ?? "", TODO_TITLE_MAX)}**`,
    task.status ? ` [${groupValue(task.status).replace(/[[\]]/g, "")}]` : "",
    task.importance && task.importance !== "normal"
      ? ` [${IMPORTANCE_LABELS[task.importance] ?? `${groupValue(task.importance).replace(/[[\]]/g, "")} importance`}]`
      : "",
    task.dueDateTime?.dateTime ? ` (Due: ${groupValue(task.dueDateTime.dateTime)})` : "",
    task.recurrence ? ` (Repeats: ${groupValue(describeRecurrence(task.recurrence), TODO_TITLE_MAX)})` : "",
    completed ? ` (Completed: ${groupValue(`${completed}${completedZone}`)})` : "",
    task.lastModifiedDateTime ? ` (Modified: ${groupValue(task.lastModifiedDateTime)})` : "",
    categories.length > 0 ? ` (Categories: ${categories.join(", ")})` : "",
    links.length > 0 ? ` (Link: ${links.join(", ")})` : "",
    mail.length > 0 ? ` (Mail: ${mail.join(", ")})` : "",
    extension === undefined ? "" : ` (Ext: ${extension})`,
    // Graph mints the id, but it is still the one value a line ends on, so it is cleaned like the rest.
    ` (ID: ${groupValue(task.id, TODO_ID_MAX).replace(/ /g, "")})`,
  ].join("")
}

export const formatTodoTaskList = (tasks: ReadonlyArray<GraphTodoTask>, extensionName?: string): string =>
  tasks.length === 0
    ? "No tasks found."
    : `# To Do Tasks\n\n${tasks.map((t) => formatTodoTaskSummary(t, extensionName)).join("\n")}`

export type TodoTaskChanges = {
  /** True for the first call of a change feed, which returns every task. */
  readonly first: boolean
  readonly tasks: ReadonlyArray<GraphTodoTask>
  readonly removed: ReadonlyArray<{ readonly id: string; readonly reason?: string }>
  readonly deltaToken: string
  readonly extensionName?: string
  readonly notes?: ReadonlyArray<string>
}

/**
 * A change feed's result: task lines in the TODO_LINE shape, then one "Removed: <id> (<reason>)"
 * line per removed task, any notes, and the token on its own "Delta token: …" line last. None of
 * the lines after the tasks starts with "- **", so a caller's item filter can't mistake them.
 */
export const formatTodoTaskChanges = (changes: TodoTaskChanges): string => {
  const lines = changes.tasks.map((t) => formatTodoTaskSummary(t, changes.extensionName))
  const removed = changes.removed.map(
    (r) => `Removed: ${groupValue(r.id, TODO_ID_MAX).replace(/ /g, "")}${r.reason ? ` (${groupValue(r.reason)})` : ""}`,
  )
  const body =
    lines.length + removed.length === 0 ? [changes.first ? "No tasks found." : "No changes."] : [...lines, ...removed]
  return [
    changes.first ? "# To Do Tasks" : "# To Do Changes",
    "",
    ...body,
    "",
    ...(changes.notes ?? []).map((n) => `Note: ${n}`),
    `Delta token: ${changes.deltaToken}`,
  ].join("\n")
}

const formatLinkedResource = (r: GraphLinkedResource): string => {
  const name = inlineText(r.displayName ?? r.applicationName ?? "Link", TODO_TITLE_MAX)
  const app = r.applicationName ? ` (${groupValue(r.applicationName)})` : ""
  const id = r.externalId ? ` [externalId: ${groupValue(r.externalId, TODO_EXTERNAL_ID_MAX)}]` : ""
  const message = Option(linkedMessageId(r)).fold(
    () => "",
    (m) => ` [message: ${m}]`,
  )
  const url = r.webUrl === undefined ? "" : ` ${displayableLinkUrl(r.webUrl) ?? "link withheld: not an http(s) URL"}`
  // A fixed label starts the line, so a displayName can't open it looking like a task line.
  return `- Link: ${name}${app}${id}${message}${url}`
}

export const formatTodoTaskDetail = (task: GraphTodoTask, extensionName?: string): string => {
  const extension = taskExtension(task, extensionName)
  const body = Option(task.body?.content).fold(
    () => "",
    (v) => v,
  )
  const categories = (task.categories ?? []).map((c) => groupValue(c)).filter((c) => c !== "")
  const links = task.linkedResources ?? []
  const linkSection = links.length > 0 ? `\n\n## Linked\n${links.map(formatLinkedResource).join("\n")}` : ""

  return `# ${inlineText(task.title ?? "Untitled", TODO_TITLE_MAX)}

## Details
- ID: ${task.id}
- Status: ${task.status ?? "notStarted"}
- Importance: ${task.importance ?? "normal"}
- Due: ${task.dueDateTime?.dateTime ?? "N/A"}
- Repeats: ${Option(task.recurrence).fold(
    () => "No",
    (r) => describeRecurrence(r),
  )}
- Completed: ${task.completedDateTime?.dateTime ?? "N/A"}
- Reminder: ${task.isReminderOn ? "Yes" : "No"}
- Categories: ${categories.length > 0 ? categories.join(", ") : "None"}${extension === undefined ? "" : `\n- Extension ${extensionName}: ${extension}`}
- Created: ${task.createdDateTime ?? ""}
- Modified: ${task.lastModifiedDateTime ?? ""}${linkSection}

## Body
${body}`
}

// Chats
const CHAT_NAMES_SHOWN = 4

// A one-on-one or untitled group chat has no topic, so its members are its name. A large group
// would make the line kilobytes long, so only the first few are listed.
const chatName = (chat: GraphChat): string => {
  const names = (chat.members ?? []).flatMap((member) => (member.displayName ? [member.displayName] : []))
  const shown = names.slice(0, CHAT_NAMES_SHOWN).join(", ")
  const more = names.length > CHAT_NAMES_SHOWN ? ` +${names.length - CHAT_NAMES_SHOWN} more` : ""
  return chat.topic ?? (names.length > 0 ? `${shown}${more}` : (chat.chatType ?? "Chat"))
}

// The last message's time, not lastUpdatedDateTime: that one tracks changes to the chat itself
// (topic, membership) and does not move when someone posts.
const chatActivity = (chat: GraphChat): string => {
  const preview = chat.lastMessagePreview
  const sender = preview?.from?.user?.displayName ?? preview?.from?.application?.displayName
  return Option(preview?.createdDateTime)
    .map((date) => ` (last message ${date}${sender ? ` from ${sender}` : ""})`)
    .orElse(() => Option(chat.lastUpdatedDateTime).map((date) => ` (updated: ${date})`))
    .getOrElse(() => "")
}

export const formatChatSummary = (chat: GraphChat): string =>
  `- **${chatName(chat)}**${chatActivity(chat)} (${chat.chatType ?? "unknown"}, ID: ${chat.id})`

export const formatChatList = (chats: ReadonlyArray<GraphChat>): string =>
  chats.length === 0 ? "No chats found." : `# Chats\n\n${chats.map(formatChatSummary).join("\n")}`

const HTML_ENTITIES: Readonly<Record<string, string>> = {
  nbsp: " ",
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
}

// A code point past U+10FFFF makes String.fromCodePoint throw, and one such entity in one message
// would fail the whole listing; it is left as written instead.
const fromCodePointOr = (codePoint: number, fallback: string): string =>
  Number.isNaN(codePoint) || codePoint > 0x10ffff ? fallback : String.fromCodePoint(codePoint)

const decodeEntities = (text: string): string =>
  text.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (entity, code: string) => {
    const lower = code.toLowerCase()
    if (lower.startsWith("#x")) return fromCodePointOr(parseInt(lower.slice(2), 16), entity)
    if (lower.startsWith("#")) return fromCodePointOr(parseInt(lower.slice(1), 10), entity)
    return HTML_ENTITIES[lower] ?? entity
  })

// Graph has no plain-text option for chat messages (unlike mail and events), so the HTML is reduced
// here: an attachment or image becomes a marker, since a message that is only one would otherwise
// read as empty; a Teams emoji keeps its alt text (a thumbs-up reply is otherwise blank); an <at>
// mention keeps its name; script and style contents go; everything else loses its tags. A tag is
// matched with quoted attributes in mind, so a ">" inside one does not leave attribute text behind.
const TAG = /<(?:[^>"']|"[^"]*"|'[^']*')*>/g
export const chatMessageText = (body?: { readonly contentType?: string; readonly content?: string }): string => {
  const content = body?.content ?? ""
  const text =
    body?.contentType?.toLowerCase() === "html"
      ? decodeEntities(
          content
            .replace(/<(script|style)\b[\s\S]*?<\/\1\s*>/gi, " ")
            .replace(/<attachment\b[^>]*>(\s*<\/attachment>)?/gi, " [attachment] ")
            .replace(/<emoji\b[^>]*?\balt="([^"]*)"[^>]*>(\s*<\/emoji>)?/gi, " $1 ")
            .replace(/<img\b[^>]*>/gi, " [image] ")
            .replace(/<(br|\/p|\/div|\/li|\/td|\/th|\/tr)\b[^>]*>/gi, " ")
            .replace(TAG, ""),
        )
      : content
  return text.replace(/\s+/g, " ").trim()
}

export type ChatMessageListOptions = {
  // The signed-in user's id, for [You] and [Mentions you]. Undefined when it could not be resolved.
  readonly meId?: string
  readonly maxChars?: number
}

export const CHAT_MESSAGE_DEFAULT_MAX_CHARS = 300

// Printed once, at the end, when the signed-in user could not be resolved, so a caller can detect it.
// It names the flags without brackets so a parser scanning lines for "[You]" cannot match the note.
// Printed at the end of a since listing that stopped at top while more messages matched.
export const CHAT_MORE_MESSAGES_NOTE = "Note: more messages match; raise top or move since later to see them."

export const CHAT_SELF_UNRESOLVED_NOTE =
  "Note: the signed-in user could not be resolved, so the You and Mentions-you flags are omitted."

// Only real messages: system events (joins, renames) carry no text worth reading, and a deleted
// message keeps its row with an empty body.
export const isReadableChatMessage = (msg: GraphChatMessage): boolean =>
  (msg.messageType ?? "message") === "message" && !msg.deletedDateTime

const chatMessageFlags = (msg: GraphChatMessage, meId?: string): string => {
  const fromApp = !msg.from?.user && Boolean(msg.from?.application)
  const importance = msg.importance?.toLowerCase()
  const mentionsMe = meId !== undefined && (msg.mentions ?? []).some((mention) => mention?.mentioned?.user?.id === meId)
  return [
    meId !== undefined && msg.from?.user?.id === meId ? "[You]" : "",
    fromApp ? "[App]" : "",
    importance === "urgent" ? "[Urgent]" : importance === "high" ? "[High importance]" : "",
    mentionsMe ? "[Mentions you]" : "",
  ]
    .filter((flag) => flag !== "")
    .map((flag) => ` ${flag}`)
    .join("")
}

export const formatChatMessageSummary = (msg: GraphChatMessage, options: ChatMessageListOptions = {}): string => {
  const from = msg.from?.user?.displayName ?? msg.from?.application?.displayName ?? "Unknown"
  const maxChars = options.maxChars ?? CHAT_MESSAGE_DEFAULT_MAX_CHARS
  const text = chatMessageText(msg.body)
  const clipped = text.length > maxChars ? `${text.slice(0, maxChars)}…` : text
  const body = clipped === "" ? "" : `\n  > ${clipped}`
  return `- **${from}** (${msg.createdDateTime ?? ""})${chatMessageFlags(msg, options.meId)} (ID: ${msg.id})${body}`
}

export const formatChatMessageList = (
  msgs: ReadonlyArray<GraphChatMessage>,
  options: ChatMessageListOptions & { readonly selfUnresolved?: boolean; readonly moreRemain?: boolean } = {},
): string => {
  const readable = msgs.filter(isReadableChatMessage)
  const note = [
    options.moreRemain ? CHAT_MORE_MESSAGES_NOTE : "",
    options.selfUnresolved ? CHAT_SELF_UNRESOLVED_NOTE : "",
  ]
    .filter((line) => line !== "")
    .map((line) => `\n\n${line}`)
    .join("")
  return readable.length === 0
    ? `No chat messages found.${note}`
    : `# Chat Messages\n\n${readable.map((msg) => formatChatMessageSummary(msg, options)).join("\n")}${note}`
}

// Auth Status
export const formatAuthStatus = (status: {
  mode: string
  authenticated: boolean
  scopes: ReadonlyArray<string>
  expiresAt?: string
}): string =>
  `# Authentication Status

- Mode: ${status.mode}
- Authenticated: ${status.authenticated ? "Yes" : "No"}
- Expires: ${status.expiresAt ?? "N/A"}

## Scopes
${status.scopes.length > 0 ? status.scopes.map((s) => `- ${s}`).join("\n") : "No scopes available"}`

// Compact scan format. Optimised for one job: letting a caller read thousands of
// message headers cheaply enough to decide which handful to open properly.
//
// Rows are pipe-delimited rather than markdown because the markdown list form spends
// roughly a third of each row on bullets, bold markers and field labels that repeat
// identically on every line. Measured against a real mailbox, 500 messages cost about
// 32,000 tokens in the standard list format and about 9,600 here — the difference
// between scanning a 15,000-message archive and giving up on it.
//
// The `ref` is a short session-local handle (see message-refs), not a Graph ID.
export const formatMessageScanRow = (msg: GraphMessage, ref: string): string => {
  const from = Option(msg.from?.emailAddress.name).fold(
    () => msg.from?.emailAddress.address ?? "Unknown",
    (v) => v,
  )

  // Minute precision: triage groups by day, and seconds are never the deciding factor.
  const received = msg.receivedDateTime?.slice(0, 16) ?? ""

  // Single-character flags keep the common case (no flags) to one empty column.
  const flags = `${msg.isRead === false ? "U" : ""}${msg.hasAttachments ? "A" : ""}`

  // Subjects are the one field worth spending characters on — it is what the caller
  // actually filters against — but a runaway subject line shouldn't blow the budget.
  const subject = (msg.subject ?? "(No Subject)").replace(/[\r\n|]+/g, " ").slice(0, 120)

  return `${ref}|${received}|${from.replace(/[|]/g, " ").slice(0, 40)}|${subject}|${flags}`
}

export const formatMessageScan = (
  messages: ReadonlyArray<GraphMessage>,
  refs: ReadonlyArray<string>,
  meta: {
    readonly folder?: string
    readonly nextCursor?: string
    readonly searched?: boolean
    /** Set when the scan addressed another mailbox; the cursor must be continued there. */
    readonly mailbox?: string
  },
): string => {
  const scope = `${meta.folder ? ` in ${meta.folder}` : ""}${meta.mailbox ? ` (${meta.mailbox})` : ""}`
  const header =
    messages.length === 0
      ? "No messages found on this page."
      : [
          `# Message scan — ${messages.length}${scope}`,
          "",
          "ref|received|from|subject|flags   (flags: U=unread, A=has attachments)",
          "Pass a ref to get_message, list_attachments, move_message or batch_move_messages in place of the message ID.",
          "",
        ].join("\n")
  const rows = messages.map((msg, i) => formatMessageScanRow(msg, refs[i]!)).join("\n")
  const more = meta.nextCursor
    ? `\n\n**INCOMPLETE — more results exist.** Re-run scan_messages with cursor: "${meta.nextCursor}"${meta.mailbox ? ` and mailbox: "${meta.mailbox}"` : " alone"} to continue.`
    : "\n\nEnd of results for this query (Graph returned no nextLink)."
  const coverage = meta.searched
    ? '\n\nSearch returns at most 1,000 results. Exhausting a search does not establish mailbox coverage; use filter (e.g. "hasAttachments eq true") and follow every cursor for a full scan.'
    : ""
  return `${header}${rows}${more}${coverage}`
}
