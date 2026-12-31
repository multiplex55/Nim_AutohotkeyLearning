## Build with -d:release -d:nimahkKeyboardTestSeam. All packets go to a
## counting sender in the benchmark process. Timings include that sender
## and the indicated generation work, including parsing for named chords.

when not defined(nimahkKeyboardTestSeam):
  {.error: "Build keyboard_packets with -d:nimahkKeyboardTestSeam".}

import std/[algorithm, monotimes, times]
import winim/lean
import nimahk/keyboard

const
  warmups = 3
  samples = 11
  iterations = 10_000

proc packetSignature(key, scan, flags: uint64): uint64 =
  key + (scan shl 16) + (flags shl 32)

proc measure(name: string; packetsPerOperation: int; expectedSignature: uint64;
             operation: proc()) =
  var observedCalls, observedPackets: int
  var signature: uint64
  configureKeyboardTest(proc(events: openArray[INPUT]): int =
    inc observedCalls
    observedPackets += events.len
    for event in events:
      signature += packetSignature(uint64(event.ki.wVk), uint64(event.ki.wScan),
                                   uint64(event.ki.dwFlags))
    events.len
  )
  defer: configureKeyboardTest(nil)

  var results: array[samples, int64]
  for sample in 0 ..< warmups + samples:
    observedCalls = 0
    observedPackets = 0
    signature = 0
    let start = getMonoTime()
    for _ in 0 ..< iterations:
      operation()
    let elapsed = (getMonoTime() - start).inNanoseconds
    if observedCalls != iterations or observedPackets != iterations * packetsPerOperation or
        signature != uint64(iterations) * expectedSignature:
      raise newException(ValueError, "Unexpected simulated keyboard packets for " & name)
    if sample >= warmups:
      results[sample - warmups] = elapsed div int64(iterations)
  results.sort()
  echo name, " samples=", samples, " warmups=", warmups,
    " operations_per_sample=", iterations, " packets_per_operation=", packetsPerOperation,
    " unit=ns/op min=", results[0], " median=", results[samples div 2], " max=", results[^1]

when isMainModule:
  echo "Simulated packet generation and counting sender only. No Windows input delivery measured."
  let chord = [leftControl, leftAlt, virtualKey(VK_RETURN, extended = true)]
  var chordSignature: uint64
  for key in [VK_LCONTROL, VK_LMENU, VK_RETURN]:
    let flags = if key == VK_RETURN: uint64(KEYEVENTF_EXTENDEDKEY) else: 0'u64
    chordSignature += packetSignature(uint64(key), 0, flags)
    chordSignature += packetSignature(uint64(key), 0, flags or uint64(KEYEVENTF_KEYUP))
  measure("typed_keypad_chord", 6, chordSignature, proc() = sendChord(chord))
  measure("named_keypad_chord", 6, chordSignature, proc() = sendChord("Ctrl+Alt+NumpadEnter"))

  var textSignature: uint64
  for unit in [0x0041'u64, 0x03A9'u64, 0xD83E'u64, 0xDD8A'u64]:
    textSignature += packetSignature(0, unit, uint64(KEYEVENTF_UNICODE))
    textSignature += packetSignature(0, unit, uint64(KEYEVENTF_UNICODE or KEYEVENTF_KEYUP))
  measure("unicode_text_packets", 8, textSignature, proc() = sendText("A\u03A9\u{1F98A}"))
