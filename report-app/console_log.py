"""Color the report's progress lines.

The terminal gets ANSI colors. The wizard window uses the same categories
with Tk text tags, so a finished subscription, a timeout, and an error
look the same in both places. The message text itself is unchanged.
"""
import logging, os, re, sys

# ok: a step finished. wait: Azure asked us to retry. error: something was
# skipped or the run stopped. warn: a note that is not a failure.
# progress: still working. info: everything else.
COLORS = {
    "ok": "\033[1;32m",
    "wait": "\033[1;33m",
    "error": "\033[1;31m",
    "warn": "\033[33m",
    "progress": "\033[36m",
}
RESET = "\033[0m"

# Readable on the wizard's light log background.
WIDGET_COLORS = {
    "ok": "#157A45",
    "wait": "#B86E00",
    "error": "#B42318",
    "warn": "#9A6700",
    "progress": "#1F4E5F",
}


def kind(message, level=logging.INFO):
    """Which color a progress line should use."""
    text = (message or "").lower()
    if ("didn't answer" in text or "timed out" in text or "timeout" in text
            or ("azure returned" in text and "retry" in text)):
        return "wait"
    if (level >= logging.ERROR or "traceback" in text or any(
            word in text for word in ("skipped", "stopped", "couldn't", "could not",
                                      "failed", "no access", "error:"))):
        return "error"
    if level >= logging.WARNING or "cancelled" in text or "worth checking" in text:
        return "warn"
    if ("cost rows," in text and "commitment" in text) or any(
            phrase in text for phrase in ("cost file written", "finished in", "report saved",
                                          "delivered ")) or re.search(r"\bbuilt \d", text):
        return "ok"
    if any(phrase in text for phrase in (
            "advisor:", "vm inventory:", "existing reservations:", "service retirements:",
            "waste checks:", "hybrid benefit:", "forecast:", "budgets:", "costs by tag",
            "savings plans:", "advisor score:", "tag compliance:", "connected to tenant")):
        return "ok"
    if ("still working" in text or "still reading" in text or text.rstrip().endswith("...")
            or any(text.lstrip().startswith(word) for word in (
                "pulling", "checking", "reading", "writing", "saving", "preparing",
                "building", "querying", "cancelling", "opening", "generating"))):
        return "progress"
    return "info"


def paint(message, category):
    color = COLORS.get(category)
    if not color:
        return message
    return color + message + RESET


def _enable_windows_ansi():
    """Older Windows consoles ignore ANSI colors until this mode is turned on."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        kernel = ctypes.windll.kernel32
        for handle_id in (-11, -12):  # stdout, stderr
            handle = kernel.GetStdHandle(handle_id)
            mode = ctypes.c_uint()
            if kernel.GetConsoleMode(handle, ctypes.byref(mode)):
                kernel.SetConsoleMode(handle, mode.value | 0x0004)
    except Exception:
        pass


class ColorHandler(logging.StreamHandler):
    """Write dashboard progress to the terminal, colored when the terminal supports it."""

    def emit(self, record):
        try:
            message = self.format(record)
            stream = self.stream
            use_color = (os.environ.get("NO_COLOR") is None and stream is not None
                         and getattr(stream, "isatty", lambda: False)())
            if use_color:
                message = paint(message, kind(message, record.levelno))
            stream.write(message + self.terminator)
            self.flush()
        except Exception:
            self.handleError(record)


def install():
    """Send the root logger to a colored terminal handler. Safe to call twice."""
    _enable_windows_ansi()
    root = logging.getLogger()
    root.setLevel(logging.INFO)
    if any(isinstance(handler, ColorHandler) for handler in root.handlers):
        return
    for handler in list(root.handlers):
        root.removeHandler(handler)
    handler = ColorHandler()
    handler.setFormatter(logging.Formatter("%(message)s"))
    root.addHandler(handler)
