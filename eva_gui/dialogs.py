# -*- coding: utf-8 -*-
"""訊息框。集中於此，方便測試時替換。"""
from PySide6.QtWidgets import QMessageBox


def _show(parent, icon, title, text, buttons, default):
    box = QMessageBox(icon, title, text, buttons, parent)
    box.setDefaultButton(default)
    for kind, name in ((QMessageBox.Ok, "確定"), (QMessageBox.Yes, "是"), (QMessageBox.No, "否")):
        if box.button(kind):
            box.button(kind).setText(name)
    return box.exec()


def warn(parent, title, text):
    _show(parent, QMessageBox.Warning, title, text, QMessageBox.Ok, QMessageBox.Ok)


def info(parent, title, text):
    _show(parent, QMessageBox.Information, title, text, QMessageBox.Ok, QMessageBox.Ok)


def ask(parent, title, text, default=True):
    """是/否問題；回傳是否按「是」。"""
    return _show(parent, QMessageBox.Question, title, text, QMessageBox.Yes | QMessageBox.No,
                 QMessageBox.Yes if default else QMessageBox.No) == QMessageBox.Yes
