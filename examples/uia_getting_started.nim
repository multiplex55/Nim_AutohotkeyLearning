import ../src/features/uia/uia

proc main() =
  let automation = initUia()
  defer: automation.shutdown()
  echo "Root element name: ", automation.rootElement().currentName()
  # Only inspect top-level windows. Never interact with an arbitrary match.
  let window = automation.findFirstByName("NimAHK disposable fixture")
  defer: window.releaseElement()
  echo "Fixture found: ", window != nil

when isMainModule:
  main()
