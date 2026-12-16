# Job Applications Tracker

Turns labelled job-application emails in Gmail into a spreadsheet of Applications and their Status history.

## Language

**Thread**:
One labelled Gmail conversation about a job application; it appears as exactly one row in the Email Log.
_Avoid_: Email, message, conversation

**Application**:
One company + role you applied to, which may span several Threads; it appears as one row in Applications.
_Avoid_: Job, position, opportunity

**Application key**:
The normalised "company | role" pair that identifies which Application a Thread belongs to.
_Avoid_: ID, match key

**Application merge**:
Folding a Thread's latest state into its Application, creating the Application if none matches.
_Avoid_: Upsert, sync

### Status

**Status**:
Where an Application currently stands: Applied, Hold, Interview, Offer or Rejected.
_Avoid_: State, stage (when you mean the current one)

**Highest stage**:
The furthest Status an Application has ever reached; Rejected never counts as progress.
_Avoid_: Max status, peak

**Status transition**:
One recorded change of an Application's Status, from the Email Log sync or a manual edit; one row in Status History.
_Avoid_: Status change event, history entry
