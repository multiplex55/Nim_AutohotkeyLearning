## Suffix matching and edit planning for application-provided, committed UTF-8 text.
## The matcher does not access the keyboard or apply the proposed replacements.

import std/[deques, options, tables, unicode]

export options

type
  HotstringCase* = enum
    hotstringExact, hotstringIgnoreCase
  HotstringEnding* = enum
    hotstringImmediate, hotstringOnBoundary
  HotstringRule* = object
    trigger*, replacement*: string
    caseMode*: HotstringCase
    ending*: HotstringEnding
  HotstringExpansion* = object
    trigger*, replacement*: string
    eraseRunes*: int
  HotstringEdit* = object
    startByte*: int ## UTF-8 byte offset from the start of the supplied prefix.
    expectedText*, replacement*: string
  MatchNode = object
    edges: Table[int32, int]
    fallback: int
    best: array[HotstringEnding, int]
  MatchStates = array[HotstringCase, int]
  HotstringMatcher* = ref object
    expansions: seq[HotstringExpansion]
    tries: array[HotstringCase, seq[MatchNode]]
    history: Deque[MatchStates]
    historyLimit: int

proc requireUtf8(text: string) =
  if validateUtf8(text) != -1:
    raise newException(ValueError, "Expected valid UTF-8 hotstring text")
  var offset = 0
  for rune in text.runes:
    let value = int32(rune)
    let width = text.runeLenAt(offset)
    let shortest =
      if value < 0x80: 1
      elif value < 0x800: 2
      elif value < 0x10000: 3
      else: 4
    if value < 0 or value > 0x10FFFF or value in 0xD800 .. 0xDFFF or width != shortest:
      raise newException(ValueError, "Expected valid UTF-8 hotstring text")
    offset += width

proc matchKey(rune: Rune; mode: HotstringCase): int32 =
  int32(if mode == hotstringIgnoreCase: rune.toLower else: rune)

proc prefer(matcher: HotstringMatcher; first, second: int): int =
  if first == 0: return second
  if second == 0: return first
  let firstLength = matcher.expansions[first].eraseRunes
  let secondLength = matcher.expansions[second].eraseRunes
  if firstLength == secondLength: min(first, second)
  elif firstLength > secondLength: first
  else: second

proc advance(trie: openArray[MatchNode]; state: int; key: int32): int =
  var current = state
  while current != 0 and key notin trie[current].edges:
    current = trie[current].fallback
  trie[current].edges.getOrDefault(key)

proc finishTrie(matcher: HotstringMatcher; mode: HotstringCase) =
  template trie: untyped = matcher.tries[mode]
  var queue = initDeque[int]()
  for child in trie[0].edges.values:
    queue.addLast(child)
  while queue.len > 0:
    let parent = queue.popFirst()
    for key, child in trie[parent].edges.pairs:
      let suffix = advance(trie, trie[parent].fallback, key)
      trie[child].fallback = suffix
      for ending in HotstringEnding:
        trie[child].best[ending] = matcher.prefer(trie[child].best[ending], trie[suffix].best[ending])
      queue.addLast(child)

proc newHotstringMatcher*(rules: openArray[HotstringRule]): HotstringMatcher =
  ## Rules match literal suffixes without Unicode normalization. Ignore-case
  ## uses Unicode lowercase mapping per scalar. Longest wins, then input order.
  ## The matcher stores configured rules and recent integer states, not a text log.
  result = HotstringMatcher(expansions: @[HotstringExpansion()],
                            history: initDeque[MatchStates]())
  for mode in HotstringCase:
    result.tries[mode] = @[MatchNode()]
  for rule in rules:
    requireUtf8(rule.trigger)
    requireUtf8(rule.replacement)
    if rule.trigger.len == 0:
      raise newException(ValueError, "Hotstring trigger cannot be empty")
    let count = rule.trigger.runeLen
    let id = result.expansions.len
    result.expansions.add HotstringExpansion(trigger: rule.trigger,
      replacement: rule.replacement, eraseRunes: count)
    result.historyLimit = max(result.historyLimit, count)
    var node = 0
    for rune in rule.trigger.runes:
      let key = matchKey(rune, rule.caseMode)
      var child = result.tries[rule.caseMode][node].edges.getOrDefault(key)
      if child == 0:
        child = result.tries[rule.caseMode].len
        result.tries[rule.caseMode].add MatchNode()
        result.tries[rule.caseMode][node].edges[key] = child
      node = child
    let best = result.tries[rule.caseMode][node].best[rule.ending]
    result.tries[rule.caseMode][node].best[rule.ending] = result.prefer(best, id)
  for mode in HotstringCase:
    result.finishTrie(mode)

proc currentStates(matcher: HotstringMatcher): MatchStates =
  if matcher.history.len > 0: matcher.history.peekLast()
  else: default(MatchStates)

proc advanceStates(matcher: HotstringMatcher; states: var MatchStates; rune: Rune) =
  for mode in HotstringCase:
    states[mode] = advance(matcher.tries[mode], states[mode], matchKey(rune, mode))

proc findMatch(matcher: HotstringMatcher; states: MatchStates;
                ending: HotstringEnding): Option[HotstringExpansion] =
  var best = 0
  for mode in HotstringCase:
    best = matcher.prefer(best, matcher.tries[mode][states[mode]].best[ending])
  if best != 0:
    result = some(matcher.expansions[best])

proc suffixStart(text: string; runeCount: int): int =
  # The text has passed strict UTF-8 validation. Skip continuation bytes to
  # find each scalar's leading byte, starting at the caret.
  result = text.len
  for _ in 0 ..< runeCount:
    if result == 0:
      break
    dec result
    while (ord(text[result]) and 0xC0) == 0x80:
      dec result

proc planHotstringEdit*(matcher: HotstringMatcher; committedBeforeCaret: string;
                        ending = hotstringImmediate): Option[HotstringEdit] =
  ## Match the supplied committed UTF-8 prefix at the caret without using or
  ## changing the matcher's stream history. A boundary-triggered call excludes
  ## the caller-verified delimiter. The host must revalidate the document,
  ## caret, and exact expected text within its own edit transaction.
  requireUtf8(committedBeforeCaret)
  if committedBeforeCaret.len == 0 or matcher.historyLimit == 0:
    return none(HotstringEdit)
  # A rule cannot match more scalars than the longest configured trigger.
  # Only scan that suffix for matches, keeping the validated prefix in place.
  var cursor = suffixStart(committedBeforeCaret, matcher.historyLimit)
  var states: MatchStates
  while cursor < committedBeforeCaret.len:
    var rune: Rune
    fastRuneAt(committedBeforeCaret, cursor, rune, true)
    matcher.advanceStates(states, rune)
  let expansion = matcher.findMatch(states, ending)
  if expansion.isSome:
    let matched = expansion.get()
    let start = suffixStart(committedBeforeCaret, matched.eraseRunes)
    result = some(HotstringEdit(startByte: start,
      expectedText: committedBeforeCaret[start .. ^1], replacement: matched.replacement))

proc reset*(matcher: HotstringMatcher) =
  ## Forget recent matching state, for example after applying an expansion
  ## or changing an input field or cursor position.
  matcher.history.clear()

proc feedText*(matcher: HotstringMatcher; text: string): Option[HotstringExpansion] =
  ## Advance through a committed text chunk and propose an immediate expansion
  ## only at its end. Feed one scalar at a time to observe interior matches.
  ## Invalid UTF-8 raises ValueError without changing state.
  requireUtf8(text)
  if text.len == 0 or matcher.historyLimit == 0:
    return none(HotstringExpansion)
  var states = matcher.currentStates()
  for rune in text.runes:
    matcher.advanceStates(states, rune)
    if matcher.history.len == matcher.historyLimit:
      discard matcher.history.popFirst()
    matcher.history.addLast(states)
  matcher.findMatch(states, hotstringImmediate)

proc feedBoundary*(matcher: HotstringMatcher): Option[HotstringExpansion] =
  ## Propose a boundary-triggered suffix and reset matching state. The caller
  ## decides which input is a boundary and whether to preserve the delimiter.
  ## eraseRunes counts only the trigger, excluding any delimiter.
  result = matcher.findMatch(matcher.currentStates(), hotstringOnBoundary)
  matcher.reset()

proc feedBackspace*(matcher: HotstringMatcher) =
  ## Undo one committed scalar in the bounded history. If older state was
  ## discarded, matching restarts from the beginning after this history ends.
  if matcher.history.len > 0:
    discard matcher.history.popLast()
