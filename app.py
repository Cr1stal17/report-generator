#!/usr/bin/env python3
"""ReportGenerator — window app. Command-line version: report_gen.py"""
from argparse import Namespace
from pathlib import Path

import customtkinter as ctk

import report_gen
from gui_common import ToolPage, open_path, run_app
from i18n import _

UPDATE_REPO = "Cr1stal17/report-generator"  # where new versions are published (GitHub Releases)
APP_NAME, VERSION = "ReportGenerator", "1.6.0"


class ReportsPage(ToolPage):
    nav_key = "nav_reports"

    def build(self):
        self.files = self.files_row(filetypes=[("Excel / CSV", "*.xlsx *.xls *.csv")])
        self.title = self.entry_row(_("gui.report_title"), _("rep.default_title"))
        default_out = Path(self.app.db.get("last_out_dir", str(Path.home()))) / f"{_('rep.default_name')}.pdf"
        self.out = self.path_row(_("gui.output"), kind="save", save_ext=".pdf", value=str(default_out))
        r = self.next_row()
        self.label(_("gui.columns"), r)
        cf = ctk.CTkFrame(self.form, fg_color="transparent")
        cf.grid(row=r, column=1, columnspan=2, sticky="w", pady=5)
        self.combos = {}
        for key in ("value", "group", "date"):
            ctk.CTkLabel(cf, text=_(f"gui.col_{key}")).pack(side="left", padx=(0, 4))
            cb = ctk.CTkComboBox(cf, values=[_("gui.auto")], width=170)
            cb.set(_("gui.auto"))
            cb.pack(side="left", padx=(0, 14))
            self.combos[key] = cb
        self.dedup = self.entry_row(_("gui.dedup_by"), hint=_("gui.dedup_hint"))
        self.button(_("gui.generate"), self.generate)
        self.b_pdf = self.button(_("gui.open_pdf"), lambda: open_path(self.result[1]), color="secondary")
        self.b_xls = self.button(_("gui.open_excel"), lambda: open_path(self.result[0]), color="secondary")
        self.b_pdf.configure(state="disabled")
        self.b_xls.configure(state="disabled")
        self.result = None

    def on_files_changed(self, files):
        auto = _("gui.auto")
        for cb in self.combos.values():
            cb.configure(values=[auto])
            cb.set(auto)
        if not files:
            return
        files = list(files)

        def job():
            src_col = _("rep.source_col")
            df, _src = report_gen.load_all(files, src_col)
            df = report_gen.coerce_types(df, src_col)
            print(_("gui.columns_found", n=len(df.columns) - 1, rows=len(df)))
            return [c for c in df.columns if c != src_col]
        self.run(job, _("gui.analyzing"), done=self.set_columns)

    def set_columns(self, cols):
        for cb in self.combos.values():
            cb.configure(values=[_("gui.auto")] + cols)

    def generate(self):
        if not self.files:
            return self.info(_("gui.add_files_first"))
        auto = _("gui.auto")
        pick = {k: (None if cb.get() in (auto, "") else cb.get()) for k, cb in self.combos.items()}
        out = Path(self.out.get().strip() or Path.home() / _("rep.default_name")).expanduser()
        self.app.db.set("last_out_dir", str(out.parent))
        a = Namespace(inputs=list(self.files), output=str(out.with_suffix("")), title=self.title.get().strip() or None,
                      dedup_by=[c.strip() for c in self.dedup.get().split(",") if c.strip()] or None, **pick)
        self.run(lambda: report_gen.run(a), _("gui.generate"), done=self.done)

    def done(self, result):
        self.result = result
        self.b_pdf.configure(state="normal")
        self.b_xls.configure(state="normal")


KW = dict(app_name=APP_NAME, version=VERSION, update_repo=UPDATE_REPO, accent=("#f2b632", "#d99e1f", "#1d1400"), pages=[("reports", ReportsPage, "📊")], size="1050x760")


if __name__ == "__main__":
    run_app(**KW)
