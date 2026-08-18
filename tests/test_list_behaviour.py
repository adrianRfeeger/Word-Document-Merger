"""Tests for the document list: ordering, dragging and removal.

The list widget is replaced with a stub so these behaviours can be tested
without opening a window.
"""

import unittest
from pathlib import Path

from merge_engine import natural_sort_key, sort_paths_naturally

try:
    import tkinter  # noqa: F401

    from app import WordMergerApp
except ImportError:  # pragma: no cover - only on builds without Tk
    WordMergerApp = None


class FakeListbox:
    """Enough of tkinter.Listbox for the list-management methods."""

    ROW_HEIGHT = 20

    def __init__(self):
        self.items = []
        self.selection = set()
        self.focused = False

    def delete(self, _first, _last=None):
        self.items = []
        self.selection = set()

    def insert(self, _index, value):
        self.items.append(value)

    def selection_set(self, index):
        self.selection.add(index)

    def curselection(self):
        return tuple(sorted(self.selection))

    def nearest(self, y):
        if not self.items:
            return -1
        return max(0, min(len(self.items) - 1, y // self.ROW_HEIGHT))

    def bbox(self, index):
        if not 0 <= index < len(self.items):
            return None
        return (0, index * self.ROW_HEIGHT, 100, self.ROW_HEIGHT)

    def winfo_height(self):
        return len(self.items) * self.ROW_HEIGHT

    def yview_scroll(self, *_args):
        pass

    def focus_set(self):
        self.focused = True


class FakeVar:
    def __init__(self, value=""):
        self.value = value

    def set(self, value):
        self.value = value

    def get(self):
        return self.value


class FakeEvent:
    def __init__(self, y, state=0):
        self.y = y
        self.state = state


class NaturalOrderTests(unittest.TestCase):
    def test_numbers_sort_by_value_not_by_text(self):
        names = ["10. Discussion.docx", "2. Abstract.docx", "1. Title page.docx", "3. Method.docx"]
        ordered = [path.name for path in sort_paths_naturally(names)]
        self.assertEqual(
            ordered,
            ["1. Title page.docx", "2. Abstract.docx", "3. Method.docx", "10. Discussion.docx"],
        )

    def test_sorting_ignores_letter_case_and_folder(self):
        names = ["/b/Chapter 9.docx", "/a/chapter 10.docx"]
        self.assertEqual(
            [path.name for path in sort_paths_naturally(names)],
            ["Chapter 9.docx", "chapter 10.docx"],
        )

    def test_key_is_comparable_for_mixed_names(self):
        names = ["intro.docx", "2 results.docx", "appendix 2b.docx", "appendix 10a.docx"]
        sorted(names, key=natural_sort_key)  # must not raise on mixed types


@unittest.skipIf(WordMergerApp is None, "Tk is unavailable in this interpreter")
class DocumentListTests(unittest.TestCase):
    def build(self, names):
        app = WordMergerApp.__new__(WordMergerApp)
        app.files = [Path(f"/docs/{name}.docx") for name in names]
        app.listbox = FakeListbox()
        app.status_var = FakeVar()
        app.output_var = FakeVar()
        app.drag_index = None
        app.drag_origin_y = 0
        app.dragging = False
        app._refresh_list()
        return app

    @staticmethod
    def order(app):
        return [path.stem for path in app.files]

    def test_added_documents_are_sorted_naturally(self):
        app = self.build([])
        app._add_paths(Path(f"/docs/{name}") for name in ("10. Discussion.docx", "2. Abstract.docx"))
        self.assertEqual(self.order(app), ["2. Abstract", "10. Discussion"])

    def test_duplicates_are_not_added_twice(self):
        app = self.build(["A"])
        app._add_paths([Path("/docs/A.docx")])
        self.assertEqual(self.order(app), ["A"])

    def test_remove_deletes_only_the_selected_rows(self):
        app = self.build(["A", "B", "C", "D"])
        app.listbox.selection = {1, 3}
        app.remove_selected()
        self.assertEqual(self.order(app), ["A", "C"])

    def test_remove_with_no_selection_says_so_and_changes_nothing(self):
        app = self.build(["A", "B"])
        app.remove_selected()
        self.assertEqual(self.order(app), ["A", "B"])
        self.assertIn("Nothing removed", app.status_var.get())

    def test_removed_document_cannot_reach_the_merge_list(self):
        app = self.build(["A", "B", "C"])
        app.listbox.selection = {1}
        app.remove_selected()
        rows = "\n".join(app.listbox.items)
        self.assertNotIn("B.docx", rows)
        self.assertNotIn(Path("/docs/B.docx"), app.files)

    def test_a_plain_click_does_not_reorder(self):
        app = self.build(["A", "B", "C"])
        app._drag_start(FakeEvent(y=5))
        app._drag_motion(FakeEvent(y=8))  # a couple of pixels of hand tremor
        app._drag_end(FakeEvent(y=8))
        self.assertEqual(self.order(app), ["A", "B", "C"])

    def test_a_deliberate_drag_reorders(self):
        app = self.build(["A", "B", "C", "D"])
        app._drag_start(FakeEvent(y=5))
        for y in (25, 45):
            app._drag_motion(FakeEvent(y=y))
        app._drag_end(FakeEvent(y=45))
        self.assertEqual(self.order(app), ["B", "C", "A", "D"])

    def test_clicking_empty_space_below_the_rows_does_not_drag(self):
        app = self.build(["A", "B"])
        app._drag_start(FakeEvent(y=500))
        self.assertIsNone(app.drag_index)
        app._drag_motion(FakeEvent(y=0))
        self.assertEqual(self.order(app), ["A", "B"])

    def test_shift_click_is_left_to_the_list_for_selection(self):
        app = self.build(["A", "B", "C"])
        app._drag_start(FakeEvent(y=5, state=0x0001))
        self.assertIsNone(app.drag_index)
        app._drag_motion(FakeEvent(y=45))
        self.assertEqual(self.order(app), ["A", "B", "C"])

    def test_move_buttons_keep_the_moved_rows_selected(self):
        app = self.build(["A", "B", "C"])
        app.listbox.selection = {2}
        app.move_up()
        self.assertEqual(self.order(app), ["A", "C", "B"])
        self.assertEqual(app.listbox.curselection(), (1,))
        app.move_down()
        self.assertEqual(self.order(app), ["A", "B", "C"])

    def test_order_preview_matches_the_list(self):
        app = self.build(["A", "B", "C"])
        self.assertEqual(app._order_preview(), "1.  A.docx\n2.  B.docx\n3.  C.docx")


if __name__ == "__main__":
    unittest.main()
