import nimahk/hotstrings

let matcher = newHotstringMatcher([
  HotstringRule(trigger: "brb", replacement: "be right back",
                caseMode: hotstringIgnoreCase, ending: hotstringOnBoundary)
])
discard matcher.feedText("BRB")
let proposal = matcher.feedBoundary()
if proposal.isSome:
  let expansion = proposal.get()
  echo "Replace ", expansion.eraseRunes, " characters with: ", expansion.replacement
