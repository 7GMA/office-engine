# Real-time collaboration

Everyone who opens the same base file in the same room edits it together, like Google Docs: changes appear live, collaborators show up as avatars and their position is drawn in their color (DOCX caret and selection, XLSX selected range, PPTX selected shape). Edits made while offline sync on reconnect.

```bash
bun run collab   # reference hub on :8787 (DATA=./collab-data or S3_BUCKET=… persists rooms)
bun run dev      # playground: open a file → "Share live" → send the link
```

```tsx
// open the room's latest snapshot and join from it: only later edits are replayed
const { snapshot } = await (await fetch(`https://hub.example.com/rooms/${id}`)).json()

<DocViewer
  src={`https://hub.example.com/rooms/${id}/file?base=${snapshot}`}
  editable
  collab={{ transport: 'wss://hub.example.com/collab', room: id, base: snapshot, user: { name: 'Ann' } }}
/>
```

`base` is the snapshot the client joins from, and `src` must be the file to open for it: `file?base=N` serves that file. For an XLSX or PPTX room it is the document at `N`. For a DOCX room it is the upload: the hub's welcome brings it to `N` (see [DOCX snapshots](#docx-snapshots)). Without `base` the client assumes the original upload (`/rooms/:room/file` without `seq` or `base`) and replays the whole history.

Without React: `mount(el, { src, collab })`, `<office-viewer src="…" collab="wss://…/collab" room="doc-42" user="Ann" base="42">`, or `startCollab(client, options)` on a `DocumentClient` (`@p10node/office-engine/collab`, no React).

## How it works

- The hub (`CollabHub`, runtime-agnostic) only orders batches of operations, keeps the log and relays presence. Plug it into any WebSocket server (`scripts/collab-server.ts` does it for Bun) or implement `Transport` for your own backend.
- Clients apply their edits immediately. When a collaborator's batch was ordered first, a client rolls its pending edits back, applies that batch, then replays its own (transformed) — so every client ends up with the same document. Newcomers join from the latest snapshot and replay the batches after it.
- Structural changes (inserting / deleting rows or columns, the sheet list, the slide list) wait for the hub's order (one round trip).
- Every copy saves the same bytes, not only the same content. An edit carries what it resolved where it was made (a sort its order, a filter its range, a format its style as content, a clear, fill, paste, format or replacement the rows its author's filter hid), so each copy applies the same thing. An edit rolled back leaves no trace in what is saved: the marks that tell the XLSX writer which rows and sections to write again go with it. Marks that a collaborator's edit set meanwhile stay. Edits whose outcome depends on their order (two changes of one sheet's validation lists, a sort among them; two that add styles) are applied in the hub's order everywhere. A formula's value is written again once the formula was computed again, whether or not the value is another: which formulas an edit computes is the same in every copy, which of them changed depends on what a copy applied before (so a workbook saved after an edit spells the values of the formulas that read the edited cells as this engine does, where the file had Excel's 17 digits). Where a file lists things the document holds as a set, the writer lists them in an order of their own, not in the order they were made: comments (as read, then by time), merged cells. What a writer must name and the document does not (a new comment author, a mention, a note's box) gets a name made from what it names, never a random one; the drawing of a sheet's notes is made at each save from the one the file had, not from the last save's. So two copies with different histories save the same file, and one copy saved twice writes it again as it was.
- A batch reaches the other clients, and is acknowledged to its author, only once it is stored (when `onBatch` returns a promise, as `RoomStore.append` does): what any client holds as the room's history is on disk. A hub that crashes or restarts loses nothing a client has, since the author of a batch not yet stored still holds it and sends it again. A client that reconnects says which batch its state ends with; if the room's history no longer has that batch there (a restored backup, a log cut), it is told to reopen instead of carrying on with a history the room no longer has.
- Every client reports a fingerprint of its document (`collab.digest`: 16 hex digits over content, not bytes) when it is quiet, and the hub compares the fingerprints of the same `seq`. If a copy differs from what a strict majority of the connected copies reported, it is told it went out of step (`diverged`) and stops, before what it saves or sends spreads the difference. When there is no majority (two copies, one each), the hub's `arbiter` decides by rebuilding the room from its log (the reference server does this). Without an arbiter, every copy in the split is told. XLSX and PPTX fingerprint their content; DOCX the file a save would write (`docxDigest`: two copies that hold the same document save the same bytes). The reference server's arbiter rebuilds a room from the nearest snapshot and the batches after it (a DOCX room with an editor that has no view). A client reports its fingerprint only to a hub whose `welcome` says it compares them, so a newer client still works with an older hub, without the check.
- A room's copies all run one revision of the operations (`OPS_REV`, said in `hello.rev`): the highest that joined. When a newer editor joins, the copies of an older one are told to load the page again (`This shared document is now edited with a newer version of the editor…`), before an operation they could not apply reaches them. A client of a revision below the room's is refused (`This shared document needs a newer version of the editor`). The revision of what a room holds is kept with its batches and snapshots (`Batch.rev`, `Snapshot.rev`), so the rule holds after a restart. A client from before revisions says none and is of revision 0. A hub does not let a room move past the revision its own build knows (`maxRev`): update the server before the clients (`compact` refuses a history made by a newer editor than the server's)
- Revision 10 reads a Markdown file as CommonMark, as another document than before. **Upgrading a Markdown room that has been edited:** a room of a Markdown file that holds operations or snapshots of an earlier revision refuses an editor that opens the file (and stays as it is for those who made them), and `compact` refuses that history. Rooms of other formats, and Markdown rooms that were never edited, need nothing. To move a room that was, use the previous release once more (in your app, a copy of the editor on a page of its own). Open the **upload** with it, `GET /rooms/:room/file?seq=0`, and join the room **without** `base`: it replays the history onto the upload. Make any edit (type a space and delete it: a copy that only joined saves the file as it was uploaded), save, and `PUT` the saved file as the new room file (`PUT /rooms/:room/file`, which starts a new history). This works as long as the room's log reaches back to the start: a room whose log was cut there cannot be moved this way. Do not open a snapshot's file (`file?base=S`) for it: a room that has a snapshot (the server takes one whenever the last editor leaves) cannot be opened from it by the previous release either, which read it as text. The person who is refused sees `Not synced`, with the reason in its tooltip

| Format | Shared as                                                         | Same thing edited at once                                                                             |
| ------ | ----------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------- |
| DOCX   | text splices per paragraph, paragraph and table states            | characters, splits, joins and deletions merge; paragraph format: last writer wins                     |
| XLSX   | cell values, formats, layout, fill / sort, row & column structure | last writer wins per cell and property; inserted / deleted rows and columns shift the other edits     |
| PPTX   | shape text, shape edits, slide list                               | last writer wins per shape                                                                            |
| all    | comments (one op per comment set / deleted)                       | last writer wins per comment; DOCX ranges travel with the text, XLSX threads move with rows / columns |

## Storage, snapshots and version history

Saving an edit never rewrites the document:

- Every batch the hub orders is appended to the room's op log. `RoomStore` buffers batches and writes them as one small segment per flush (every 250 ms on S3).
- Every `SNAPSHOT_EVERY` batches, and when the last editor leaves, the server replays the new batches onto the latest snapshot (`compact`, on a worker thread) and stores the result as the next snapshot. That is the only time the document file is written again. A DOCX snapshot also stores its `init` (see [DOCX snapshots](#docx-snapshots)).
- Snapshots and the op log together are the version history: the document at any `seq` is the nearest older snapshot plus the batches up to `seq`. Each batch records its `time` and `user`.
- Downloading needs no server work: the browser exports the document it already holds.
- A room's file should have no password. Everyone who opens a [protected file](api.md#password-protected-files) in a room is asked for it, and the edits are shared, but the server has no password: it cannot take snapshots, build a version or settle copies that differ (`compact` needs the document open), and the edits it stores are not encrypted. Save the file without its password first (the viewer does) and upload that.

`RoomStore` works on any key → bytes store (`BlobStore`: `get` / `put` / `list` / `delete`):

| Key                                       | Content                                                     |
| ----------------------------------------- | ----------------------------------------------------------- |
| `{room}/head.json`                        | latest snapshot: `{ epoch, seq, size, name, type, time }`   |
| `{room}/{epoch}/snap/{seq}.bin`           | the document at `seq` (`0`: the uploaded file)              |
| `{room}/{epoch}/snap/{seq}.json` / `.ctx` | snapshot metadata / merge context                           |
| `{room}/{epoch}/snap/{seq}.init`          | DOCX: the operations that bring the upload to `seq`         |
| `{room}/{epoch}/ops/{first}-{last}.jsonl` | ordered batches, one segment per flush                      |

Uploading a new file starts a new epoch and deletes the previous one. The upload (`0.bin`) is kept, whatever `KEEP` says, while a kept snapshot is joined by opening it.

### Reference server

| Variable         | Default | Meaning                                                                                                              |
| ---------------- | ------- | -------------------------------------------------------------------------------------------------------------------- |
| `PORT`           | `8787`  | HTTP + WebSocket port                                                                                                |
| `DATA`           | –       | store rooms in this directory                                                                                        |
| `S3_BUCKET`      | –       | store rooms in S3; credentials from `S3_REGION`, `S3_ENDPOINT`, `S3_ACCESS_KEY_ID`… (or `AWS_*`), see `Bun.S3Client` |
| `PREFIX`         | –       | key prefix in the store                                                                                              |
| `SNAPSHOT_EVERY` | `500`   | batches between snapshots (`0`: only when a room goes idle)                                                          |
| `KEEP`           | `0`     | snapshots kept per room; `0` keeps all (full history), otherwise older snapshots and their batches are deleted       |

| Request                                | Result                                                                                                      |
| -------------------------------------- | ----------------------------------------------------------------------------------------------------------- |
| `PUT /rooms/:room/file`                | sets the room's document (body = file, header `X-File-Name`) and starts a new history                       |
| `GET /rooms/:room`                     | `{ name, size, seq, snapshot, peers }`                                                                      |
| `GET /rooms/:room/file?base=S`         | the file to open to join from snapshot `S` (header `X-Collab-Base`): the document at `S`, a DOCX room's upload |
| `GET /rooms/:room/file?seq=N`          | the document at `N`, for a person to keep (Range support, header `X-Collab-Seq`); between snapshots it is built on demand. A deck's holds nothing of what was deleted (`downloadCopy`) |
| `GET /rooms/:room/file`                | the uploaded file (`seq` 0)                                                                                 |
| `GET /rooms/:room/history?after=N`     | `{ seq, snapshots: [{ seq, size, time }], edits: [{ seq, time, user }] }`                                   |
| `ws://…/collab`                        | hub protocol (`src/collab/protocol.ts`)                                                                     |

### Your own backend

```ts
import { CollabHub, RoomStore, compact, type BlobStore } from '@p10node/office-engine/collab'
import { DocumentClient } from '@p10node/office-engine/core'

const store = new RoomStore(myBlobStore)              // e.g. S3: get / put / list / delete
const hub = new CollabHub({
  onBatch: (room, b) => store.append(room, b),         // a promise: sent to the clients once stored
  loadLog: (room) => store.load(room),                 // may return a promise
  onIdle: (room) => void takeSnapshot(room),
  arbiter: (room, seq) => digestAt(room, seq),         // optional: settles copies that disagree with no majority
})

/** the fingerprint of the room's document at `seq`, rebuilt from the stored log (as `takeSnapshot`, then `collab.digest`) */
async function digestAt(room: string, seq: number) {
  const head = await store.head(room)
  if (!head || head.seq > seq) return undefined          // (the nearest older snapshot works too: see scripts/collab-server.ts)
  // the file a snapshot is replayed onto: its own, or the upload for a DOCX one (`store.opens`)
  const client = await DocumentClient.open(new Blob([(await store.file(room, (await store.opens(room, head.seq))!))!]), { worker: false })
  try {
    await compact(client, { from: (await store.snapshot(room, head.seq))!, batches: await store.batches(room, head.seq, seq) })
    return (await client.direct('collab.digest')) ?? undefined
  } finally {
    client.destroy()
  }
}

async function takeSnapshot(room: string) {
  const r = hub.rooms.get(room)
  const head = await store.head(room)
  if (!r || !head || r.seq <= head.seq) return
  const base = new Blob([(await store.file(room, (await store.opens(room, head.seq))!))!])
  const open = () => DocumentClient.open(base, { worker: false })
  const client = await open()
  // `fresh`: a DOCX snapshot's `init` is checked on another copy of the upload (it throws rather than give a wrong one)
  const snap = await compact(client, { from: (await store.snapshot(room, head.seq))!, batches: r.log.filter((b) => b.seq > head.seq), fresh: open })
  const file = new Uint8Array(await (await client.call('save')).arrayBuffer())
  client.destroy()
  if (await store.save(room, head, { ...snap, sites: r.nextSite }, file)) hub.snapshot(room, snap)
}
```

- A snapshot carries a merge context (`ctx`, the last `window` = 1000 batches as applied), so batches still based on an older state (an editor coming back online) merge correctly for clients that joined from it.
- `hub.snapshot()` keeps `retain` (1000) batches below the latest snapshot in memory for clients reconnecting from older states; older ones must reopen the document.
- A batch based further back than `maxBehind` (4000) batches, or below what the room still has, is refused: the sender is told to reopen the document. Sequenced, it would stop every client that receives it, and every one that replays the log later.
- Who may edit is the server's to say: `hub.connect(send, { readOnly: true })` relays presence and refuses ops (a viewer that cannot edit is otherwise only kept from editing by its own page).
- `compact` works headless, DOCX included (with an editor that has no view). Run it on a worker (`DocumentClient.open(file, { worker: () => new Worker(…) })`) so large sheets don't block the server.

### DOCX snapshots

DOCX operations name paragraphs and runs as the uploaded file has them: paragraph ids are given in reading order, and runs point to the runs of the source. A file saved from a snapshot would number them otherwise, and the history after it would land elsewhere. So a DOCX room keeps its upload as the file every copy opens. A snapshot adds the operations that bring the upload there (`Snapshot.init`, worked out by `compact`):

- what the history did to the document as a whole (styles, page, headers and footers), its pictures, links and comments, in the log's order;
- the top-level blocks that are not as the upload has them, region by region, each replaced by what the document holds there. A table of the upload in which only the text of cells changed is not replaced: the paragraphs that changed are (in the file it stays the upload's own table).

A client that joins from such a snapshot opens the upload (`file?base=S`). The hub's `welcome` sends it `init`, which it applies before the batches after `S`. Every copy then has the same paragraph ids, whether it joined before the snapshot or after it. `origin`, the fingerprint of the upload as a copy holds it once opened, guards the join. A host that opened another file (the document at `S`, `file?seq=S`) would have the history applied a second time. Its session stops instead, with a message that names the base file. A client from before this version does not say that it can apply `init`. The hub refuses it such a snapshot (`This shared document needs a newer version of the editor`); it can still join from the upload while the room's log goes back to it.

The snapshot's own file, `{seq}.bin`, is the document at `seq`: it is what `file?seq=S` serves (version history, downloads).

**A snapshot is a file for joining, not for a person.** A presentation's snapshot holds what was deleted from its slides (charts and their workbooks, documents, videos, link addresses) until it is opened and saved. Whatever you hand to a person, a download or a version from the history, must be made that way: pass the stored or built file through `downloadCopy` (as the reference server does for `file?seq=N`), and serve the file as it is only to a client that joins from it (`base=S`). Other packages come back unchanged, the same snapshot gives the same bytes each time (so a download can be resumed), and a file it cannot read, or whose note it cannot read, is an error: never send the input in its place. The upload (version 0) is served as it came.

Snapshots taken before the note existed have none: what was deleted before them stays in them and in the versions built on them.

```ts
import { downloadCopy } from '@p10node/office-engine/collab'
const file = await downloadCopy(bytes, (blob) => DocumentClient.open(blob, { worker }))
```

Given `fresh` (a function that opens another copy of the upload), `compact` applies the `init` it worked out to that copy, as a joining client would. The fingerprint must be the one of the document the history built, or `compact` throws and there is no snapshot. The room then goes on as before: newcomers open the upload and replay the history. The reference server passes it for every snapshot.

### XLSX and PPTX snapshots

An XLSX or PPTX snapshot is the document saved at `seq`, and a client joins from it by opening that file (`file?base=S`). The copy it then holds is the copy of a client that was there from the upload: the same fingerprint, and the same bytes when it saves. Three things make that so.

**An operation says what it does.** Nothing a copy would have to hold from before the snapshot goes into applying one:

| operation | carries | instead of |
| --- | --- | --- |
| a text edit in a slide (`text`) | the paragraphs it writes, as XML (`xml`: every paragraph of the text, those the edit did not change as they were; none: the edit did nothing where it was made, its shape being gone) | references to the runs of the text as the file first had it (`paras`), which a file saved since no longer has |
| undo / redo (`revert`) | what the operation taken back had changed (`rec`): cells with their formats as content, layout, rules; shapes before and after. `null`: the copy that takes it back holds no record of it, and nothing is taken back anywhere | the name of that operation, for each copy to look up its own record of it |
| a picture inserted in a slide | the part that holds its image (`media`) | the key it was sent under |

The copy that makes the edit works the content out (the first time it applies the operation) and shares the operation with it. Every other copy, a rebase and `compact` apply what it says. The references a slide's text model gives (`k`, `src`) are a copy's own: they name the text as it is now, so a word made bold stays bold when the text is typed in again, and a reference taken from an older model keeps its meaning. An operation from before this (a text edit with `paras` only, a `revert` with no `rec`) is still applied, by the copies that hold what it names.

**The store keeps a comment as the file gives it back.** `comments.set` makes it so before it stores it: the time to the second; in a workbook the id as a GUID (made from the id given when that is none: the comment still answers to the id it was given), the author without initials, one thread per cell (a thread set on a cell that has one answers it, and the hub's order says which of two set at once is the thread); in a presentation the place on the grid the file counts in (EMU), inside the slide. A thread anchored to a shape stays where the document has it when the shape moves: it is then written anchored to its slide. Text is kept without the characters XML has no place for. The people a presentation's comment mentions are kept as reading the file finds them (in its text, a name and an id, the longest name first): the file has no mention of its own, so a copy that read them and one that was given them may hold two people of one name in another order, and the fingerprint leaves the mentions out. It also leaves out what a file does not hold: a reply whose thread is gone, a thread on no cell or slide, the place in its file of a filter criterion kept as read.

**What was deleted from a slide** stays in the copy, for undo, and a save leaves it out. A snapshot is a file others join from, so `compact` keeps it in (`collab.pptx.keep`) and notes in the file what was deleted (`office-engine/deleted.xml`, which no relationship leads to): a copy that joins saves what the others do, and can apply an undo. A snapshot's file therefore still holds a deleted chart or video, and is for joining only: a person gets it through `downloadCopy` (see [XLSX and PPTX snapshots](#xlsx-and-pptx-snapshots)), which opens and saves it.

**A save is the document.** A save writes into a copy of the package and keeps nothing: the document, the workbook or the presentation goes on as if it had not been saved, and what it saves later is what a copy that never saved does. What a save of a workbook or a presentation writes does not depend on the file that was opened either:

- the persons / authors list is the people the comments name, in the order of their ids, and goes with the last comment;
- a comment part made for a sheet is numbered as the sheet's part is; the shapes of a sheet's notes are numbered by their cells; a note that moved says its id (`guid`), and is read again under it;
- what is added to a package's lists stands where the list as it is says (the content types before the first greater name; the relationships made here after the file's own, by id), and a list left empty is no part;
- a row that holds nothing, sheet views that say nothing and the name of a filter that is gone are not written.

DOCX keeps its own rule (the upload is the file every copy opens), and its saved bytes are unchanged.

## Limitations

- An OpenDocument text file is edited in a room as the Word document it is converted to, and saved as one: `nativeOdf` has no effect there. A file that is open with it cannot be taken into a room: `startCollab` throws, and `DocViewer`, given `collab` later, reports the error and keeps the file with its edits, read-only, to be saved. Give `collab` together with the file, or open the file again
- Undo / redo only touches your own changes: a cell someone else typed over since is left as they left it. In a document, undo of typing in a paragraph someone else typed in since takes back your characters only; where the two changes are of the same characters, or yours was a change of formatting, that step is left out. A change of several paragraphs (a split, a join, lines pasted, a deletion from one paragraph to another) is not taken back or made again once someone else changed one of those paragraphs, also at the same moment: the step is left out, and a step before it as well where the place of its text is not known any more. When two people delete or type over the same text in a paragraph at the same moment and both undo that, the text is there twice
- A slide someone else adds, moves or deletes does not end the text you are typing in another slide: it goes on in its slide (the editing ends when that slide itself is deleted)
- A formula typed while someone else inserts / deletes rows or columns, or renames a sheet, is rewritten with that operation (it reads the cells meant)
- A cell edit carries the `locale` its numbers were typed in ([API](api.md#numbers-typed-in-a-locale)), and what they were read as there (below): every participant and `compact` hold 1.5 for `1,5` typed with `de-DE`, whatever their own `locale` and number data. A participant running an older version is told to load the newer editor
- A cell edit is the value its author entered, read once where it was typed: if one person types `50` into a General cell while another formats the cell `0%`, every copy holds 50, shown as 5000%, where one user typing into the formatted cell would get 50% (and `50` typed into a `0%` cell while another makes it General stays 0.5).
- A cell edit says what each of its cells was read as on the machine it was typed on (`CellInput.read`: a number and the format typing gives it, TRUE / FALSE, an error value, text, text after an apostrophe, or a formula, which is sent with its `=` also when typed as `+A1`, `-A1` or `@SUM(…)`). Every other copy, a server and a replay apply that and read nothing again, so it does not matter that their number and date data differ. A format given to the cell meanwhile stays; a cell formatted as Text meanwhile takes the input as text. The edit's `locale` and `year` are what it was typed with and decide nothing for cells that carry a reading; a cell without one is read with `locale` as before operations revision 3, and a reading that is malformed leaves the input as text
- A DOCX snapshot's `init` grows with how much of the document changed since the upload, not with the length of the history. Every picture inserted in the room travels in it, even one that was deleted since: a shared undo may bring it back
- An undo of a large change carries that change (every cell of a paste, with its formats): the operation is about as large as the one it takes back
- An undo says the value, the formula and the format of a cell, the layout and the rules. What the uploaded file held of a cell beyond that (the fonts inside a rich text, a picture in a cell, a what-if table) comes back only in a copy whose file still has it: one that joined from a snapshot taken after the cell was typed over saves the cell's plain value. A filter criterion of a kind kept as read (custom, top 10, date, colour) stays through an undo while the filter has it; an undo that puts back a filter that was taken off puts it back without that criterion, for everyone
- A thread that a sort moved stays where it is when the sort is undone and another thread was set meanwhile on the cell it came from (a cell holds one thread)
- A workbook comment is kept under a GUID: one set with another id is listed under the GUID made from it
- In a document, what two people do to one paragraph at the same moment is both kept: text typed inside a range someone else makes bold, deletes or types over (and what its author takes out of it again stays out); text typed in a paragraph someone else splits (Enter), joins to the one before it, or gives a style or a list (it goes to the half of the split it was typed in). It is kept as well when someone else changes the table it is in (rows, columns, a merge, borders), pastes a table into the paragraph, or deletes from one paragraph to another across a table (typed inside what is deleted, it stays where the ends were joined). Enter, a join and lines pasted in the paragraphs of such a deletion are kept with it too. Only what is typed in a cell goes with the cell, when that, its row, column or table is deleted. An edit of a range that a pasted table cuts in two may apply to one part of it. Enter, a join and paragraph formats in a cell stay too when its table is changed; a style or a list given to a paragraph while someone else pastes a table into it may be lost. Two changes of whole paragraphs at once (splits, joins, pastes, deletions) are both kept too: what one of them deleted is gone, what neither did is there once, and every split and join stands; pastes over the same lines leave the text of both, one after the other. Of two formats given to the same paragraphs or text, the one sequenced last stays, and so it is with a change of paragraphs made by an editor too old to say what text it found. Two changes of one table at once (two rows added) are not merged: the one sequenced last is what stays
- In a spreadsheet, a sort moves the rows as it found them, for everyone: a cell typed at the same moment goes with its row, wherever the sort put it, and a formula typed reads the cells of its row there (the rows are not sorted again by the new value). A sort of more than 20,000 rows is sorted again by each participant instead, from the cells as the room has them when the sort is sequenced (the same rows for all), and a cell typed in it at that moment stays at its place
- A command on a selection leaves out the rows its author's filter hid, for everyone: a filter set at the same moment changes nothing of what it writes. A merge made while someone else filters is applied for all, also where the filter has hidden cells it drops (Undo brings them back)
- A filter hides the rows as it found them, for everyone: a cell typed at the same moment does not show or hide its row. A filter that hides more than 20,000 separate runs of rows is worked out again by each participant instead, from the cells as the room has them when the filter is sequenced (the same rows for all)
- The cell you are typing in and your selection follow their rows and columns when someone else inserts, deletes or sorts them; when the row or column of the cell you type in is deleted, the typing is given up, with a message
- Deleting rows / columns can't be undone while collaborating
- Undoing your own row or column insert follows what happened since: rows that others inserted among yours, or that were deleted, are left as they are. Rows that hold something entered since the insert (a value, a formula, a comment, by anyone) stay, with a message, and the next undo is of what you did before the insert. Only what someone types there while the undo is on its way to the room goes with the rows, as with any deletion: a moment, or, when the connection broke under it, until you are back
- Shared undo in a spreadsheet or a presentation puts back only what that change changed, and only where nobody changed it since. A column width, a merge, a row height, a shape or a slide background that someone else changed afterwards stays as they left it. A data validation change is not undone if someone changed the rules in its range since
- Importing a delimited file (`xlsx.import`) is refused in a shared session: add a sheet and set its cells instead
- An edit that would cut through an array formula, a table or a PivotTable ([API](api.md#core-api-no-react)) is refused where it is made, before it is shared; what the room sends is applied by every copy alike. Where two edits each allowed on its own meet (an undo brings an array back while someone else types in its range), the typed value stays, the array is one no more and its first cell keeps the formula for itself; the other cells that were not typed over come back as plain values, not as results that follow the formula
- A header cell of a table is the name of its column. A formula that names the column by its old name, typed while someone else renamed it, comes out naming it by the new one; two columns given one name at the same moment are told apart by a number, the same for everyone; a column renamed twice ends with the name sequenced last. A formula typed while someone else deletes the column it names reads `#REF!`; while someone deletes the sheet of its table, it keeps the name and computes an error. Taking back an edit names the columns after their header cells as they are then. One case is not followed: a header typed that got another name in the room than on its author's screen (the name was taken or freed by someone at the same moment), and a formula the same author typed with the screen's name before hearing of it, which keeps that name.
- In a spreadsheet, a comment follows its row through a sort. In a sort of more than 20,000 rows (one that every participant sorts again for themselves), a comment stays at its row number
- One hub process per room. A batch is sent and acknowledged only once stored, so a crash loses nothing a client has, but an edit reaches the others only after its write (on S3, up to the 250 ms flush)
- A session that stops (a reset room, a copy out of step, a batch too old to merge) leaves the document as it is. Your changes that are not in the shared copy are still in it, and the message says how many: save the copy before reopening, or they are lost. They are not merged back into the shared document
- The reference server has no authentication — put it behind your own auth
- A new session on the same opened document (the `collab` prop changed its user, its color or the hub's address) goes on from where the last one was. One for another `room` or `base` on that document stops with an error: open the document again for it
- Clients merge concurrent batches the same way only when they run the same version. From revision 1 on (0.23: operations that carry their content, see [XLSX and PPTX snapshots](#xlsx-and-pptx-snapshots)) the hub sees to it: a room does not mix revisions. Between versions of one revision, and for a hub from before revisions, it is still the deployment's to keep: a room should not mix versions from before and after 0.21
