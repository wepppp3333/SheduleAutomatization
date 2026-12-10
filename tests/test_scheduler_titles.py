import ast
from pathlib import Path
import re
from types import SimpleNamespace
import unittest
from unittest.mock import Mock


def scheduler_functions():
    # Extract only the helpers used by these focused unit tests.
    path = Path(__file__).resolve().parents[1] / "barco/scheduler/automation.py"
    tree = ast.parse(path.read_text(encoding="utf-8"))
    names = {"normalize_title", "titles_match", "schedule_show"}
    module = ast.Module(
        body=[node for node in tree.body
              if isinstance(node, ast.FunctionDef) and node.name in names],
        type_ignores=[],
    )
    namespace = {"re": re}
    exec(compile(module, str(path), "exec"), namespace)
    return namespace


class SchedulerTitleTests(unittest.TestCase):
    def test_yo_is_equivalent_to_e(self):
        functions = scheduler_functions()
        self.assertEqual(functions["normalize_title"]("Пингвинёнка"), "пингвиненка")
        self.assertTrue(functions["titles_match"](
            "Приключения пингвинёнка", "Приключения пингвиненка"))

    def test_selected_title_used_for_new_row_and_final_confirmation(self):
        functions = scheduler_functions()
        selected = "Плетеный мужик"
        old_row = SimpleNamespace(id="old-selected-row")
        new_row = SimpleNamespace(id="new-selected-row")
        day = Mock()
        day.find_elements.return_value = [old_row]
        exists = Mock(side_effect=[False, True])
        wait = Mock()
        wait.until.side_effect = lambda predicate: predicate("driver")
        functions.update({
            "By": SimpleNamespace(CLASS_NAME="class name"),
            "format_time_12h": Mock(return_value="05:40 PM"),
            "show_exists": exists,
            "get_day_view": Mock(return_value=day),
            "click_free_hour_line": Mock(),
            "choose_show_in_popover": Mock(return_value=selected),
            "wait_for_new_show_row": Mock(return_value=new_row),
            "row_title": Mock(return_value=selected),
            "row_start_time": Mock(return_value="04:55 AM"),
            "open_move_dialog": Mock(return_value="modal"),
            "set_modal_datetime": Mock(),
        })
        functions["schedule_show"]("driver", wait, 0, {
            "title": "Плетёный муж", "date": "14.11.2026", "time": "17:40"})
        functions["wait_for_new_show_row"].assert_called_once_with(
            "driver", 0, selected, {old_row.id})
        self.assertEqual(exists.call_args.args, ("driver", 0, selected, 17, 40))


if __name__ == "__main__":
    unittest.main()
