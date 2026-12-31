import nimahk/logging

let logger = newLogger(level = llInfo, structured = true)
logger.debug("Checking sample job")
logger.info("Sample job completed", [("job", "example"), ("result", "ok")])
