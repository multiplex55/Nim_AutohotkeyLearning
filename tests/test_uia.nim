import std/[unittest]

when defined(windows):
  import ../src/features/uia/uia

  suite "uia":
    test "init and root element":
      let automation = initUia()
      defer: automation.shutdown()
      check automation.rootElement() != nil

    test "findFirst returns nil for missing elements":
      let automation = initUia()
      defer: automation.shutdown()
      let missing = automation.findFirstByName("UIA-NON-EXISTENT", tsDescendants)
      defer: missing.releaseElement()
      check missing == nil

    test "fromPoint retrieves an element":
      let automation = initUia()
      defer: automation.shutdown()
      let element = automation.fromPoint(0, 0)
      defer: element.releaseElement()
      check element != nil
else:
  static:
    echo "Skipping UIA tests on non-Windows platforms."
