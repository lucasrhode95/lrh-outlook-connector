# Outlook Connector Roadmap

Open work only. What the connector must do, its settled decisions and its ownership boundaries are in the
[requirements](requirements.md); how it is built is in the [architecture](architecture.md); dated live
evidence is in the [research record](api-research.md). Delete an item once it is done.

Work is split by what it needs:

- **Implementation** is code still to write.
- **Decisions** wait for the user.
- **Live verification** checks something on a real mailbox before it is built or relied on. It becomes
  implementation only if the check succeeds.

Each item opens with a fictional example of the problem today, then says what the item changes, decides
or checks.

Snapshot **2026-12-15**.

## Implementation

### Bugs

None open.

### Improvements

None open.

### Enhancements

#### Confirm every send with the person, like rule changes

An agent drafts a reply to a customer and calls `send_draft` straight away, without showing it to anyone.
The email goes out. The tool's description says to send only on the user's explicit request, but nothing
enforces it: a single call sends.

**Change:** `send_draft` follows the rule-write flow
([architecture §8.13](architecture.md#813-inbox-rules)). The call without `user_confirmation` sends nothing and
returns `status: proposed`, what will go out (recipients, subject, attachments, size) and a `confirmation`
code bound to the account and the draft's current revision. The agent shows that to the person and repeats
the call with the code only after they approve. A code for a draft that has changed since is refused. The
send itself, the size check and the unknown-outcome handling stay as they are.

#### Reply tree for branch-aware conversations (parked)

Alice sends a proposal. Bob replies to all. Carol forwards it to Dan, who replies to Carol. `get_conversation`
returns them as one flat list, oldest first, so Dan's reply reads as if it answered Bob.

The headers hold up: `In-Reply-To` always equals the last `References` entry, and in a sample of recent mail
16 conversations had two answers to the same parent
([research §3.5](api-research.md#35-conversations)). Exchange splits off notification chains whose subject
changes, even when their headers link them.

**Change**, when it is unparked:

- Build the reply tree from `In-Reply-To`, across conversation ids where a forward or a subject change
  left the conversation.
- Offer a merged chronological view, with each message labeled by its branch.

## Decisions

None open.

## Live verification

Checks against a real mailbox. Each needs the user's authorization for the live read it makes. Record the
dated result in the research record.

### HTML-to-text conversion across mail clients

A colleague pastes a screenshot into a reply in Outlook desktop. Nobody knows yet which CID Outlook
desktop gives it, or how Exchange's text shows it. The
[2026-10-18 matrix](api-research.md#html-to-text-body) covers only these sources:

- Drafts created through Outlook Web Service (OWS), and their self-delivery.
- Binary paste in Outlook Web.
- Gmail MIME replies written through an integration.

**Check** the same cases with:

- Outlook desktop.
- Apple Mail.
- Gmail's browser and mobile editors.

Cover their generated CIDs, native quotation and `uniqueBody` behavior. Also check whether other
deployments' mail filters expose or duplicate hidden previews.

### Fresh-account consent

A second user installs the connector and runs `outlook-connector auth` for the first time. The calendar
grants have only been checked on one account. If the new account is refused:

- `m365.search`: `search_calendar_events` fails.
- `outlook.calendar` (the Teams client): `list_calendar_events` fails.

**Check** both grants on a new account before relying on them.

### Shared and delegated calendars

You ask: "What does Alex have on Thursday?" Alex shared a calendar with you. Only your own calendars are in
reach today. Your secondary calendars read fine through Graph
([research §3.8](api-research.md#38-calendar-through-the-teams-client-graph-profile)), but the tested
mailbox had no calendar shared by or delegated from someone else.

**Check**, on a mailbox that has one, with the `outlook.calendar` token's `Calendars.Read.Shared`:

- A calendar another user shared, as it appears in `GET /me/calendars`.
- A delegate's read of another user's calendar through `/users/{address}/calendar`.
