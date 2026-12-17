## ADDED Requirements

### Requirement: The client implements the editor session contract

The ordered client SHALL implement `EditorCollaborationSession` and SHALL attach through `CollaborationDocumentPort`, with no change to the editor.

#### Scenario: Attach

- **WHEN** a host creates an ordered client and passes it to the collaboration module
- **THEN** the editor SHALL attach its port, and `attached` SHALL become true

### Requirement: Local edits are admitted or refused before they commit

`gateOperations` SHALL translate each supported `TreeDocOp` into changes and apply them to the local list inside an undo record. It SHALL return a refusal code, and change nothing, when an op is not supported, cannot be translated, or the list refuses it. It SHALL refuse an empty batch from an opaque write with `ordered-opaque-write`.

#### Scenario: Typing

- **WHEN** a person types in suggesting mode
- **THEN** the client SHALL admit the ops, queue one change, and send it

#### Scenario: Unsupported op

- **WHEN** an op such as `insertDrawing` with a new image file arrives
- **THEN** the client SHALL return `ordered-unsupported-op`, and the editor SHALL not commit

#### Scenario: A key lands while the editor takes the room's change

- **WHEN** a key waits to be typed as the room's change arrives, and a host that reads the editor on each change lands it while the editor takes the list's version
- **THEN** the client SHALL send the key's change, and the key SHALL stay on both editors

### Requirement: The screen follows the list

After a local commit, the client SHALL publish the list's version of each touched paragraph that differs from the editor's. For a remote change, the client SHALL publish only the touched paragraphs through `applyRemotePackage`.

#### Scenario: Placement difference

- **WHEN** the engine places typed text on the other side of a bookmark end than the list
- **THEN** the editor SHALL show the list's version after the commit

### Requirement: Pending changes are applied again on top of server changes

When a server change arrives, the client SHALL take back its pending changes, apply the server change, and apply its pending changes again. A pending change that no longer applies SHALL be refused and reported to the host.

#### Scenario: Concurrent typing at one place

- **WHEN** two people type at the same place at the same time
- **THEN** both editors SHALL end with the same document as the server

### Requirement: Undo touches only the person's own suggestions

Undo SHALL emit a new change that takes back the person's last own change. It SHALL NOT change other people's text. Undo of a change without an inverse SHALL be refused by name.

#### Scenario: Undo after another person's change

- **WHEN** Ana types, Ben types after it, and Ana presses Undo
- **THEN** Ana's text SHALL go and Ben's text SHALL stay on both editors

#### Scenario: The organiser undoes a direct edit

- **WHEN** the organiser deletes text directly that holds Ana's pending insertion, and presses Undo
- **THEN** the text SHALL show again, Ana's insertion SHALL show again as her pending insertion, and both editors SHALL end with the same document as the server

#### Scenario: A party cannot take back a direct edit

- **WHEN** a party sends a `revert` change
- **THEN** the server SHALL refuse it by name (`policy-direct`) and change nothing

### Requirement: Reconnect and restart

The client SHALL keep pending changes and the undo records of unsaved changes until the server sends `saved`. After a reconnect it SHALL go back to the server's order number and send its own changes again. After a `reload` with the reason `writer` or `slow`, it SHALL connect again by itself. After a `reload` with the reason `version`, `protocol` or `closed`, it SHALL keep a copy of unsent changes for the host.

#### Scenario: Server restart

- **WHEN** the server restarts at order number 57 and the client is at 61
- **THEN** the client SHALL take back 58 to 61, send its own changes among them again, and end equal to the server

#### Scenario: A restart loses an upload

- **WHEN** the organiser's picture is stored, and the server restarts before it orders the picture's change, with a storage that does not hold the picture
- **THEN** the client SHALL upload the picture again before it sends the change, and end equal to the server

### Requirement: Follow the room to its next file

After a `reload` with the reason `file`, the client SHALL open the room's next file, apply again its own changes that the room did not order, drop those the room would refuse, report each change's outcome to the host, and send the rest.

#### Scenario: The room moves to its next file

- **WHEN** Ana has typed words that the room did not order, and the room closes into its next file
- **THEN** Ana's client SHALL open the next file, apply her words again, report them as kept, send them, and end equal to the server, with each word once

#### Scenario: A decision waits for an earlier change

- **WHEN** the organiser's picture waits for its upload, the organiser asks for a decision, and the room closes into its next file
- **THEN** the client SHALL not send the decision before the picture's change, SHALL apply the picture's change again on the next file, upload the picture again, and report the decision as not answered

### Requirement: Presence

The client SHALL send its selection as paragraph id and offset, and SHALL show other people's selections. Presence SHALL need no order.

#### Scenario: Remote caret

- **WHEN** Ben moves his caret
- **THEN** Ana's editor SHALL show Ben's caret at the same characters
