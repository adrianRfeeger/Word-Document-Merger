"""Word Document Merger desktop application."""

from __future__ import annotations

import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from merge_engine import MergeError, merge_documents, sort_paths_naturally


class WordMergerApp:
    BG = "#F4F6F8"
    PANEL = "#FFFFFF"
    TEXT = "#172033"
    MUTED = "#5B6472"
    BORDER = "#D7DCE4"
    ACCENT = "#2563EB"
    ACCENT_ACTIVE = "#1D4ED8"
    SELECTION = "#DCEAFE"

    # A press has to travel this far before it counts as a reorder drag.
    # Without it, the tiny movement in an ordinary click silently shuffled
    # rows, so the merge order stopped matching what the user had arranged.
    DRAG_THRESHOLD_PIXELS = 6
    # Shift, Control and Command are used for selecting, never for dragging.
    MODIFIER_MASK = 0x0001 | 0x0004 | 0x0008 | 0x0010 | 0x0020 | 0x0040

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Word Document Merger")
        self.root.geometry("900x620")
        self.root.minsize(720, 500)
        self.root.configure(background=self.BG)

        self.files: list[Path] = []
        self.drag_index: int | None = None
        self.drag_origin_y: int = 0
        self.dragging = False
        self.output_var = tk.StringVar()
        self.page_breaks_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(value="Add Word documents to begin.")
        self.last_output: Path | None = None
        self.action_widgets: list[tk.Widget] = []

        self._configure_style()
        self._build_interface()

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        # Tk's native macOS theme can render dark-on-dark when the OS uses dark
        # appearance. Clam accepts explicit colours and stays readable in both
        # macOS appearances.
        style.theme_use("clam")
        style.configure("TFrame", background=self.BG)
        style.configure("TLabel", background=self.BG, foreground=self.TEXT, font=("Helvetica Neue", 11))
        style.configure("Title.TLabel", background=self.BG, foreground=self.TEXT, font=("Helvetica Neue", 24, "bold"))
        style.configure("Subtitle.TLabel", background=self.BG, foreground=self.MUTED, font=("Helvetica Neue", 12))
        style.configure(
            "TButton",
            background=self.PANEL,
            foreground=self.TEXT,
            bordercolor=self.BORDER,
            lightcolor=self.PANEL,
            darkcolor=self.BORDER,
            padding=(12, 7),
            font=("Helvetica Neue", 11),
        )
        style.map(
            "TButton",
            background=[("pressed", "#E5E9EF"), ("active", "#EEF1F5"), ("disabled", "#E8EBEF")],
            foreground=[("disabled", "#9299A5")],
            bordercolor=[("focus", self.ACCENT), ("active", "#B8C0CC")],
        )
        style.configure(
            "Primary.TButton",
            background=self.ACCENT,
            foreground="#FFFFFF",
            bordercolor=self.ACCENT,
            lightcolor=self.ACCENT,
            darkcolor=self.ACCENT,
            font=("Helvetica Neue", 12, "bold"),
            padding=(18, 10),
        )
        style.map(
            "Primary.TButton",
            background=[("pressed", "#1E40AF"), ("active", self.ACCENT_ACTIVE), ("disabled", "#9DB7E9")],
            foreground=[("disabled", "#F0F4FC")],
            bordercolor=[("focus", "#93C5FD"), ("active", self.ACCENT_ACTIVE)],
        )
        style.configure(
            "TLabelframe",
            background=self.BG,
            bordercolor=self.BORDER,
            lightcolor=self.BORDER,
            darkcolor=self.BORDER,
            relief="solid",
        )
        style.configure(
            "TLabelframe.Label",
            background=self.BG,
            foreground=self.TEXT,
            font=("Helvetica Neue", 11, "bold"),
        )
        style.configure(
            "TEntry",
            fieldbackground=self.PANEL,
            foreground=self.TEXT,
            insertcolor=self.TEXT,
            bordercolor=self.BORDER,
            lightcolor=self.BORDER,
            darkcolor=self.BORDER,
            padding=7,
        )
        style.map("TEntry", bordercolor=[("focus", self.ACCENT)], lightcolor=[("focus", self.ACCENT)])
        style.configure("TCheckbutton", background=self.BG, foreground=self.TEXT, font=("Helvetica Neue", 11))
        style.map(
            "TCheckbutton",
            background=[("active", self.BG)],
            foreground=[("disabled", "#9299A5")],
            indicatorcolor=[("selected", self.ACCENT), ("!selected", self.PANEL)],
        )
        style.configure(
            "Vertical.TScrollbar",
            background="#C8CED8",
            troughcolor="#EEF1F5",
            bordercolor="#EEF1F5",
            arrowcolor=self.MUTED,
        )
        style.configure(
            "Horizontal.TProgressbar",
            background=self.ACCENT,
            troughcolor="#E3E7ED",
            bordercolor="#E3E7ED",
            lightcolor=self.ACCENT,
            darkcolor=self.ACCENT,
        )
        style.configure("Status.TLabel", background=self.BG, foreground=self.MUTED, font=("Helvetica Neue", 11))

    def _build_interface(self) -> None:
        outer = ttk.Frame(self.root, padding=24)
        outer.pack(fill="both", expand=True)

        ttk.Label(outer, text="Word Document Merger", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            outer,
            text="Add .docx files, drag them into order, then create one combined document.",
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(3, 18))

        content = ttk.Frame(outer)
        content.pack(fill="both", expand=True)
        content.columnconfigure(0, weight=1)
        content.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(content)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        for text, command in (
            ("Add files…", self.add_files),
            ("Add folder…", self.add_folder),
            ("Remove", self.remove_selected),
            ("Clear", self.clear_files),
        ):
            button = ttk.Button(toolbar, text=text, command=command)
            button.pack(side="left", padx=(0, 8))
            self.action_widgets.append(button)

        list_frame = ttk.Frame(content)
        list_frame.grid(row=1, column=0, sticky="nsew")
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)

        self.listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            activestyle="none",
            font=("Helvetica Neue", 12),
            background=self.PANEL,
            foreground=self.TEXT,
            selectbackground=self.SELECTION,
            selectforeground=self.TEXT,
            disabledforeground="#9299A5",
            borderwidth=1,
            relief="solid",
            highlightthickness=1,
            highlightbackground=self.BORDER,
            highlightcolor=self.ACCENT,
            exportselection=False,
        )
        self.listbox.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.listbox.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.listbox.configure(yscrollcommand=scrollbar.set)
        self.listbox.bind("<Button-1>", self._drag_start, add="+")
        self.listbox.bind("<B1-Motion>", self._drag_motion)
        self.listbox.bind("<ButtonRelease-1>", self._drag_end)
        # macOS sends <BackSpace> for the key labelled Delete, so the original
        # <Delete>-only binding never fired on a Mac.
        for sequence in ("<Delete>", "<BackSpace>", "<KP_Delete>"):
            self.listbox.bind(sequence, lambda _event: self.remove_selected())
        self.action_widgets.append(self.listbox)

        order_buttons = ttk.Frame(list_frame)
        order_buttons.grid(row=0, column=2, sticky="n", padx=(10, 0))
        for label, command in (("Move up", self.move_up), ("Move down", self.move_down)):
            button = ttk.Button(order_buttons, text=label, command=command, width=12)
            button.pack(pady=(0, 8))
            self.action_widgets.append(button)

        ttk.Label(
            content,
            text="Documents merge top to bottom. Drag a row to move it, or select rows and use Remove.",
            foreground=self.MUTED,
        ).grid(
            row=2, column=0, sticky="w", pady=(7, 15)
        )

        output_frame = ttk.LabelFrame(content, text="Output", padding=12)
        output_frame.grid(row=3, column=0, sticky="ew")
        output_frame.columnconfigure(0, weight=1)
        self.output_entry = ttk.Entry(output_frame, textvariable=self.output_var)
        self.output_entry.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        browse_button = ttk.Button(output_frame, text="Choose…", command=self.choose_output)
        browse_button.grid(row=0, column=1)
        page_break_check = ttk.Checkbutton(
            output_frame,
            text="Start each document on a new page",
            variable=self.page_breaks_var,
        )
        page_break_check.grid(row=1, column=0, columnspan=2, sticky="w", pady=(10, 0))
        self.action_widgets.extend([self.output_entry, browse_button, page_break_check])

        footer = ttk.Frame(content)
        footer.grid(row=4, column=0, sticky="ew", pady=(16, 0))
        footer.columnconfigure(0, weight=1)
        self.status_label = ttk.Label(footer, textvariable=self.status_var, style="Status.TLabel")
        self.status_label.grid(row=0, column=0, sticky="w")
        self.progress = ttk.Progressbar(footer, mode="indeterminate", length=130)
        self.progress.grid(row=0, column=1, padx=12)
        self.progress.grid_remove()
        self.reveal_button = ttk.Button(footer, text="Show in Finder", command=self.reveal_output, state="disabled")
        self.reveal_button.grid(row=0, column=2, padx=(0, 8))
        self.merge_button = ttk.Button(footer, text="Merge documents", command=self.start_merge, style="Primary.TButton")
        self.merge_button.grid(row=0, column=3)
        self.action_widgets.append(self.merge_button)

    def _describe_count(self) -> str:
        count = len(self.files)
        return f"{count} document{'s' if count != 1 else ''}"

    def _refresh_list(self, selected: list[int] | None = None, status: str | None = None) -> None:
        """Redraw the list from ``self.files``.

        ``self.files`` is the single source of truth: the numbered rows shown
        here are exactly the documents, in exactly the order, that a merge will
        use.
        """
        self.listbox.delete(0, tk.END)
        for index, path in enumerate(self.files, start=1):
            self.listbox.insert(tk.END, f"{index}.  {path.name}    —    {path.parent}")
        for index in selected or []:
            if 0 <= index < len(self.files):
                self.listbox.selection_set(index)
        self.status_var.set(status or f"{self._describe_count()} ready, merging top to bottom.")

    def add_files(self) -> None:
        names = filedialog.askopenfilenames(
            title="Choose Word documents",
            filetypes=[("Word documents", "*.docx")],
        )
        # The file dialog does not report the order in which files were
        # clicked, so a chosen batch is sorted by name rather than left in
        # whatever order the dialog happened to return.
        self._add_paths(Path(name) for name in names)

    def add_folder(self) -> None:
        folder_name = filedialog.askdirectory(title="Choose a folder containing Word documents")
        if not folder_name:
            return
        folder = Path(folder_name)
        self._add_paths(folder.glob("*.docx"))

    def _add_paths(self, paths) -> None:
        existing = {path.resolve() for path in self.files}
        candidates = [
            path.expanduser().resolve()
            for path in paths
            if not path.name.startswith("~$")
        ]
        added = []
        skipped = 0
        for resolved in sort_paths_naturally(candidates):
            if resolved in existing:
                skipped += 1
                continue
            self.files.append(resolved)
            existing.add(resolved)
            added.append(len(self.files) - 1)

        if added and skipped:
            status = f"Added {len(added)}, skipped {skipped} already in the list. {self._describe_count()} ready."
        elif added:
            status = f"Added {len(added)}. {self._describe_count()} ready, merging top to bottom."
        elif skipped:
            status = f"Nothing added — those {skipped} document(s) are already in the list."
        else:
            status = None
        self._refresh_list(added, status)
        if self.files and not self.output_var.get().strip():
            self.output_var.set(str(self.files[0].parent / "Merged document.docx"))

    def remove_selected(self) -> None:
        selected = list(self.listbox.curselection())
        if not selected:
            # Previously this failed silently, so it was easy to believe a
            # document had been removed when it was still in the merge list.
            self.listbox.focus_set()
            self.status_var.set("Nothing removed — select the row or rows you want to remove first.")
            return

        removed = [self.files[index].name for index in selected]
        for index in sorted(selected, reverse=True):
            del self.files[index]

        if self.files:
            keep = [min(selected[0], len(self.files) - 1)]
        else:
            keep = []
        detail = removed[0] if len(removed) == 1 else f"{len(removed)} documents"
        self._refresh_list(keep, f"Removed {detail}. {self._describe_count()} left to merge.")

    def clear_files(self) -> None:
        if not self.files:
            self.status_var.set("The list is already empty.")
            return
        self.files.clear()
        self._refresh_list(status="Cleared the list. Add Word documents to begin.")

    def move_up(self) -> None:
        selected = list(self.listbox.curselection())
        if not selected or selected[0] == 0:
            return
        for index in selected:
            self.files[index - 1], self.files[index] = self.files[index], self.files[index - 1]
        self._refresh_list([index - 1 for index in selected])

    def move_down(self) -> None:
        selected = list(self.listbox.curselection())
        if not selected or selected[-1] == len(self.files) - 1:
            return
        for index in reversed(selected):
            self.files[index + 1], self.files[index] = self.files[index], self.files[index + 1]
        self._refresh_list([index + 1 for index in selected])

    def _row_at(self, y: int) -> int | None:
        """Return the row index under ``y``, or None for empty space."""
        if not self.files:
            return None
        index = self.listbox.nearest(y)
        if not 0 <= index < len(self.files):
            return None
        box = self.listbox.bbox(index)
        if box is None:
            return None
        top, height = box[1], box[3]
        # ``nearest`` snaps to the closest row, so a click in the blank area
        # under the last row used to grab that row and drag it.
        if not top - 2 <= y <= top + height + 2:
            return None
        return index

    def _drag_start(self, event: tk.Event) -> None:
        self.dragging = False
        self.drag_origin_y = event.y
        if event.state & self.MODIFIER_MASK:
            self.drag_index = None  # Shift/Command clicks are for selecting.
            return
        self.drag_index = self._row_at(event.y)

    def _drag_motion(self, event: tk.Event) -> str | None:
        if self.drag_index is None or not self.files:
            return None
        if not self.dragging:
            if abs(event.y - self.drag_origin_y) < self.DRAG_THRESHOLD_PIXELS:
                return None  # Still just a click; leave selection to Tk.
            self.dragging = True

        height = self.listbox.winfo_height()
        if event.y < 0:
            self.listbox.yview_scroll(-1, "units")
        elif event.y > height:
            self.listbox.yview_scroll(1, "units")

        target = self.listbox.nearest(event.y)
        target = max(0, min(target, len(self.files) - 1))
        if target != self.drag_index:
            item = self.files.pop(self.drag_index)
            self.files.insert(target, item)
            self.drag_index = target
            self._refresh_list([target], f"Moved {item.name} to position {target + 1}.")
        return "break"

    def _drag_end(self, _event: tk.Event) -> str | None:
        was_dragging = self.dragging
        self.drag_index = None
        self.dragging = False
        return "break" if was_dragging else None

    def choose_output(self) -> None:
        initial_dir = self.files[0].parent if self.files else Path.home()
        name = filedialog.asksaveasfilename(
            title="Save merged document",
            initialdir=initial_dir,
            initialfile="Merged document.docx",
            defaultextension=".docx",
            filetypes=[("Word document", "*.docx")],
        )
        if name:
            self.output_var.set(name)

    def _order_preview(self, limit: int = 12) -> str:
        rows = [f"{index}.  {path.name}" for index, path in enumerate(self.files, start=1)]
        if len(rows) > limit:
            hidden = len(rows) - limit
            rows = rows[: limit - 1] + [f"…  {hidden + 1} more", rows[-1]]
        return "\n".join(rows)

    def start_merge(self) -> None:
        if not self.files:
            messagebox.showwarning("Nothing to merge", "Add at least one Word document first.")
            return

        output_text = self.output_var.get().strip()
        if not output_text:
            messagebox.showwarning("Choose an output", "Choose where to save the merged document.")
            return
        output = Path(output_text).expanduser()

        # Confirming the exact list makes it verifiable that only the
        # documents still on screen are merged, and only in this order.
        question = (
            f"These {self._describe_count()} will be merged in this order:\n\n"
            f"{self._order_preview()}\n\n"
            f"Saving as: {output.name}"
        )
        if output.exists():
            question += "\n\nThis replaces the existing file of that name."
        if not messagebox.askokcancel("Confirm merge order", question):
            self.status_var.set("Merge cancelled. Nothing was written.")
            return

        self._set_busy(True)
        source_files = list(self.files)
        page_breaks = self.page_breaks_var.get()
        threading.Thread(
            target=self._merge_worker,
            args=(source_files, output, page_breaks),
            daemon=True,
        ).start()

    def _merge_worker(self, source_files: list[Path], output: Path, page_breaks: bool) -> None:
        def report(index: int, total: int, path: Path) -> None:
            self.root.after(0, self.status_var.set, f"Adding {index} of {total}: {path.name}")

        try:
            merged = merge_documents(source_files, output, page_breaks=page_breaks, progress=report)
        except MergeError as exc:
            self.root.after(0, self._merge_failed, str(exc))
        else:
            self.root.after(0, self._merge_finished, merged)

    def _set_busy(self, busy: bool) -> None:
        state = "disabled" if busy else "normal"
        for widget in self.action_widgets:
            try:
                widget.configure(state=state)
            except tk.TclError:
                pass
        if busy:
            self.reveal_button.configure(state="disabled")
            self.progress.grid()
            self.progress.start(12)
            self.status_var.set("Preparing documents…")
        else:
            self.progress.stop()
            self.progress.grid_remove()

    def _merge_failed(self, detail: str) -> None:
        self._set_busy(False)
        self.status_var.set("Merge failed. No output was changed.")
        messagebox.showerror("Could not merge documents", detail)

    def _merge_finished(self, output: Path) -> None:
        self._set_busy(False)
        self.last_output = output
        self.reveal_button.configure(state="normal")
        self.status_var.set(f"Finished: {output.name}")
        messagebox.showinfo("Merge complete", f"Your merged document was saved as:\n\n{output}")

    def reveal_output(self) -> None:
        if self.last_output and self.last_output.exists():
            if sys.platform == "darwin":
                subprocess.run(["open", "-R", str(self.last_output)], check=False)
            elif sys.platform.startswith("win"):
                subprocess.run(["explorer", "/select,", str(self.last_output)], check=False)
            else:
                subprocess.run(["xdg-open", str(self.last_output.parent)], check=False)


def main() -> None:
    root = tk.Tk()
    # Keep the controller alive for the full Tk event loop. In particular, its
    # StringVar instances and background-task callbacks must not be collected.
    root.application = WordMergerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
