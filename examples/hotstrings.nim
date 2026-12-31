import std/os
import nimahk/hotstrings

proc demonstrateStreaming() =
  let matcher = newHotstringMatcher([
    HotstringRule(trigger: "brb", replacement: "be right back",
                  caseMode: hotstringIgnoreCase, ending: hotstringOnBoundary)
  ])
  discard matcher.feedText("BRB")
  let proposal = matcher.feedBoundary()
  if proposal.isSome:
    let expansion = proposal.get()
    echo "Replace ", expansion.eraseRunes, " characters with: ", expansion.replacement

type Document = object
  text: string
  revision, caretByte: int

proc applyEdit(document: var Document; plannedRevision, caretByte: int;
               edit: HotstringEdit): bool =
  # Check and replace in the same editor transaction on the owning thread.
  if document.revision != plannedRevision or document.caretByte != caretByte or
      edit.startByte < 0 or
      caretByte < edit.startByte or caretByte > document.text.len or
      caretByte - edit.startByte != edit.expectedText.len or
      document.text[edit.startByte ..< caretByte] != edit.expectedText:
    return false
  document.text = document.text[0 ..< edit.startByte] & edit.replacement &
    document.text[caretByte .. ^1]
  document.caretByte = edit.startByte + edit.replacement.len
  inc document.revision
  true

proc verifyCommittedEdit() =
  let matcher = newHotstringMatcher([
    HotstringRule(trigger: "brb", replacement: "再見",
                  caseMode: hotstringIgnoreCase, ending: hotstringOnBoundary)
  ])
  let prefix = "🦊 BRB"
  var document = Document(text: prefix & " / next", revision: 1, caretByte: prefix.len)
  let plannedRevision = document.revision
  # The editor has identified the space delimiter and keeps it outside the prefix.
  let edit = matcher.planHotstringEdit(prefix, hotstringOnBoundary).get()
  doAssert edit.expectedText == "BRB"

  doAssert not document.applyEdit(plannedRevision - 1, prefix.len, edit)
  var changed = Document(text: "🦊 BBB / next", revision: plannedRevision, caretByte: prefix.len)
  doAssert not changed.applyEdit(plannedRevision, prefix.len, edit)
  doAssert changed.text == "🦊 BBB / next"
  var moved = document
  moved.caretByte = 0
  doAssert not moved.applyEdit(plannedRevision, prefix.len, edit)
  doAssert document.applyEdit(plannedRevision, prefix.len, edit)
  doAssert document.text == "🦊 再見 / next"
  echo "Verified committed hotstring edit and stale edit rejection"

if commandLineParams() == @["--verify-committed-edit"]:
  verifyCommittedEdit()
else:
  demonstrateStreaming()
