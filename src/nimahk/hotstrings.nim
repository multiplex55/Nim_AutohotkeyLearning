## Stateful suffix matching for application-provided, committed UTF-8 text.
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

proc findMatch(matcher: HotstringMatcher; ending: HotstringEnding): Option[HotstringExpansion] =
  let states = matcher.currentStates()
  var best = 0
  for mode in HotstringCase:
    best = matcher.prefer(best, matcher.tries[mode][states[mode]].best[ending])
  if best != 0:
    result = some(matcher.expansions[best])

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
    for mode in HotstringCase:
      states[mode] = advance(matcher.tries[mode], states[mode], matchKey(rune, mode))
    if matcher.history.len == matcher.historyLimit:
      discard matcher.history.popFirst()
    matcher.history.addLast(states)
  matcher.findMatch(hotstringImmediate)

proc feedBoundary*(matcher: HotstringMatcher): Option[HotstringExpansion] =
  ## Propose a boundary-triggered suffix and reset matching state. The caller
  ## decides which input is a boundary and whether to preserve the delimiter.
  ## eraseRunes counts only the trigger, excluding any delimiter.
  result = matcher.findMatch(hotstringOnBoundary)
  matcher.reset()

proc feedBackspace*(matcher: HotstringMatcher) =
  ## Undo one committed scalar in the bounded history. If older state was
  ## discarded, matching restarts from the beginning after this history ends.
  if matcher.history.len > 0:
    discard matcher.history.popLast()
