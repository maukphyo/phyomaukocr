import os
import gi
gi.require_version("Gtk", "3.0")
gi.require_version("Vte", "2.91")
from gi.repository import Gtk, Vte, GLib


class TerminalPane(Gtk.Box):
    def __init__(self, on_status=None):
        super().__init__(orientation=Gtk.Orientation.VERTICAL, spacing=0)
        self.on_status = on_status

        self.term = Vte.Terminal()
        self.term.set_scroll_on_output(True)
        self.term.set_scrollback_lines(10000)
        self.term.set_mouse_autohide(True)

        try:
            from gi.repository import Pango
            self.term.set_font(Pango.FontDescription.from_string("Monospace 10"))
        except Exception:
            pass

        scroller = Gtk.ScrolledWindow()
        scroller.set_vexpand(True)
        scroller.set_policy(Gtk.PolicyType.AUTOMATIC, Gtk.PolicyType.AUTOMATIC)
        scroller.add(self.term)
        self.pack_start(scroller, True, True, 0)

        self.term.connect("child-exited", self._on_child_exited)
        self.spawn_shell()

    def spawn_shell(self):
        blocked = {"LD_LIBRARY_PATH", "PYTHONHOME", "PYTHONPATH"}
        env = [f"{k}={v}" for k, v in os.environ.items() if k not in blocked]

        self.term.spawn_async(
            Vte.PtyFlags.DEFAULT,
            GLib.get_home_dir(),
            ["/bin/bash", "-l"],
            env,
            GLib.SpawnFlags.DEFAULT,
            None,
            None,
            -1,
            None,
            self._on_spawn_finished,
        )

    def _on_spawn_finished(self, terminal, pid, error, user_data=None):
        if error is not None:
            if self.on_status:
                self.on_status(f"Shell error: {error.message}")
            return
        self._child_pid = pid
        if self.on_status:
            self.on_status(f"Shell ready (PID {pid})")
    def _on_child_exited(self, terminal, status):
        if self.on_status:
            self.on_status(f"Shell exited (status {status})")

    def send_text(self, text: str):
        self.term.feed_child(text.encode("utf-8"))

    def run_command(self, cmd: str):
        cleaned = cmd.strip()
        if not cleaned:
            return
        self.send_text(cleaned + "\n")

    def interrupt(self):
        self.send_text("\x03")

    def clear_screen(self):
        self.send_text("\x1b[2J\x1b[3J\x1b[H")
