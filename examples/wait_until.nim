import nimahk

var attempts = 0
proc ready(): bool =
  inc attempts
  attempts >= 3

echo waitUntil(ready, timeout = initDuration(seconds = 1))
