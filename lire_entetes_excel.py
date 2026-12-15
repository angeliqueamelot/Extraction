from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.worksheet import Worksheet


def read_headers(file_path: str | Path) -> list[object]:
    """Lit les entêtes de la première ligne de la feuille active."""
    workbook = load_workbook(file_path, read_only=True, data_only=True)
    try:
        worksheet = workbook.active
        headers = next(
            worksheet.iter_rows(min_row=1, max_row=1, values_only=True), ()
        )
        while headers and headers[-1] is None:
            headers = headers[:-1]
        return list(headers)
    finally:
        workbook.close()


def remove_unselected_columns(
    worksheet: Worksheet, selected_columns: list[int]
) -> None:
    selected = set(selected_columns)
    columns_to_remove = [
        column
        for column in range(1, worksheet.max_column + 1)
        if column not in selected
    ]

    ranges: list[list[int]] = []
    for column in columns_to_remove:
        if ranges and column == ranges[-1][1] + 1:
            ranges[-1][1] = column
        else:
            ranges.append([column, column])

    for start, end in reversed(ranges):
        worksheet.delete_cols(start, end - start + 1)


def main() -> None:
    root = tk.Tk()
    root.title("Lire les entêtes Excel")
    root.geometry("800x500")
    root.minsize(600, 400)

    file_label = tk.Label(root, text="Aucun fichier sélectionné", wraplength=460)
    list_frame = tk.Frame(root)
    list_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)

    header_canvas = tk.Canvas(list_frame, height=120, highlightthickness=0)
    header_row = tk.Frame(header_canvas)
    header_canvas.create_window((0, 0), window=header_row, anchor=tk.NW)
    checkbox_vars: list[tk.BooleanVar] = []

    def update_scroll_region(_event: tk.Event) -> None:
        header_canvas.configure(scrollregion=header_canvas.bbox("all"))

    header_row.bind("<Configure>", update_scroll_region)
    active_file: Path | None = None

    def open_file() -> None:
        nonlocal active_file
        file_path = filedialog.askopenfilename(
            title="Choisir un fichier Excel",
            filetypes=[
                ("Fichiers Excel", "*.xlsx *.xlsm"),
                ("Tous les fichiers", "*.*"),
            ],
        )
        if not file_path:
            return

        try:
            headers = read_headers(file_path)
        except (
            OSError,
            ValueError,
            KeyError,
            BadZipFile,
            InvalidFileException,
        ) as error:
            messagebox.showerror(
                "Erreur de lecture",
                f"Impossible de lire ce fichier Excel :\n{error}",
            )
            return

        for widget in header_row.winfo_children():
            widget.destroy()
        checkbox_vars.clear()
        if headers:
            for index, header in enumerate(headers, start=1):
                header_cell = tk.Frame(header_row)
                header_cell.pack(side=tk.LEFT, padx=10, pady=25)

                display_header = "(entête vide)" if header is None else str(header)
                header_label = tk.Label(
                    header_cell,
                    text=f"{index}. {display_header}",
                    font=("Helvetica", 14),
                )
                header_label.pack(side=tk.LEFT)

                checkbox_var = tk.BooleanVar(master=root, value=False)
                checkbox_vars.append(checkbox_var)
                tk.Checkbutton(
                    header_cell,
                    variable=checkbox_var,
                    onvalue=True,
                    offvalue=False,
                ).pack(side=tk.LEFT)
                header_label.bind(
                    "<Button-1>",
                    lambda _event, var=checkbox_var: var.set(not var.get()),
                )
        else:
            tk.Label(
                header_row,
                text="Aucune entête trouvée sur la première ligne.",
                font=("Helvetica", 14),
            ).pack(padx=10, pady=25)

        file_label.config(text=Path(file_path).name)
        active_file = Path(file_path)

    def show_preview(
        source_path: Path,
        selected_columns: list[int],
        headers: list[str],
        rows: list[list[str]],
    ) -> None:
        preview_window = tk.Toplevel(root)
        preview_window.title(f"Aperçu avant sauvegarde - {source_path.name}")
        preview_window.geometry("900x450")

        tk.Label(
            preview_window,
            text="Vérifiez les colonnes et les premières lignes avant d'enregistrer.",
        ).grid(row=0, column=0, columnspan=2, sticky=tk.W, padx=8, pady=8)

        columns = [f"column_{index}" for index in range(len(headers))]
        preview = ttk.Treeview(
            preview_window,
            columns=columns,
            show="headings",
        )
        for column, header in zip(columns, headers):
            preview.heading(column, text=header)
            preview.column(column, width=180, minwidth=100, stretch=True)
        for row in rows:
            preview.insert("", tk.END, values=row)

        vertical_scrollbar = ttk.Scrollbar(
            preview_window, orient=tk.VERTICAL, command=preview.yview
        )
        horizontal_scrollbar = ttk.Scrollbar(
            preview_window, orient=tk.HORIZONTAL, command=preview.xview
        )
        preview.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set,
        )
        preview.grid(row=1, column=0, sticky="nsew")
        vertical_scrollbar.grid(row=1, column=1, sticky="ns")
        horizontal_scrollbar.grid(row=2, column=0, sticky="ew")
        preview_window.grid_rowconfigure(1, weight=1)
        preview_window.grid_columnconfigure(0, weight=1)

        def cancel_preview() -> None:
            preview_window.destroy()

        def save_copy() -> None:
            output_file = filedialog.asksaveasfilename(
                parent=preview_window,
                title="Enregistrer la copie du classeur",
                initialdir=str(source_path.parent),
                initialfile=f"{source_path.stem}_selection{source_path.suffix}",
                defaultextension=source_path.suffix,
                filetypes=[
                    ("Fichier Excel", f"*{source_path.suffix}"),
                ],
            )
            if not output_file:
                return

            output_path = Path(output_file)
            if output_path.suffix.lower() != source_path.suffix.lower():
                messagebox.showerror(
                    "Extension incorrecte",
                    f"Enregistrez la copie avec l'extension {source_path.suffix}.",
                    parent=preview_window,
                )
                return
            if output_path.resolve() == source_path.resolve():
                messagebox.showerror(
                    "Fichier source",
                    "Choisissez un autre nom pour ne pas remplacer le classeur original.",
                    parent=preview_window,
                )
                return

            workbook = None
            try:
                workbook = load_workbook(
                    source_path,
                    keep_vba=source_path.suffix.lower() == ".xlsm",
                )
                remove_unselected_columns(workbook.active, selected_columns)
                workbook.save(output_path)
            except (
                OSError,
                ValueError,
                KeyError,
                BadZipFile,
                InvalidFileException,
            ) as error:
                messagebox.showerror(
                    "Erreur de création",
                    f"Impossible de créer la copie du classeur :\n{error}",
                    parent=preview_window,
                )
                return
            finally:
                if workbook is not None:
                    workbook.close()

            preview_window.destroy()
            messagebox.showinfo(
                "Copie créée",
                f"La copie a été enregistrée sous :\n{output_path}",
                parent=root,
            )

        button_frame = tk.Frame(preview_window)
        button_frame.grid(row=3, column=0, columnspan=2, pady=8)
        tk.Button(
            button_frame,
            text="Annuler",
            command=cancel_preview,
        ).pack(side=tk.LEFT, padx=5)
        tk.Button(
            button_frame,
            text="Enregistrer la copie",
            command=save_copy,
        ).pack(side=tk.LEFT, padx=5)
        preview_window.protocol("WM_DELETE_WINDOW", cancel_preview)

    def create_copy() -> None:
        if active_file is None:
            messagebox.showwarning(
                "Aucun fichier",
                "Ouvrez d'abord un classeur Excel.",
            )
            return

        selected_columns = [
            index
            for index, checkbox_var in enumerate(checkbox_vars, start=1)
            if checkbox_var.get()
        ]
        if not selected_columns:
            messagebox.showwarning(
                "Aucune colonne sélectionnée",
                "Cochez au moins une colonne à conserver.",
            )
            return

        preview_workbook = None
        try:
            preview_workbook = load_workbook(
                active_file,
                read_only=True,
                data_only=True,
            )
            worksheet = preview_workbook.active
            preview_row_limit = min(worksheet.max_row or 10, 10)
            preview_rows_iterator = worksheet.iter_rows(
                min_row=1,
                max_row=preview_row_limit,
                values_only=True,
            )
            header_row = next(preview_rows_iterator, ())
            preview_headers = [
                (
                    "(entête vide)"
                    if column > len(header_row) or header_row[column - 1] is None
                    else str(header_row[column - 1])
                )
                for column in selected_columns
            ]
            preview_rows = [
                [
                    (
                        ""
                        if column > len(row) or row[column - 1] is None
                        else str(row[column - 1])
                    )
                    for column in selected_columns
                ]
                for row in preview_rows_iterator
            ]
        except (
            OSError,
            ValueError,
            KeyError,
            BadZipFile,
            InvalidFileException,
        ) as error:
            messagebox.showerror(
                "Erreur de création",
                f"Impossible de préparer l'aperçu :\n{error}",
            )
            return
        finally:
            if preview_workbook is not None:
                preview_workbook.close()

        show_preview(active_file, selected_columns, preview_headers, preview_rows)

    button_frame = tk.Frame(root)
    button_frame.pack(pady=(15, 8))
    tk.Button(button_frame, text="Ouvrir", command=open_file).pack(
        side=tk.LEFT, padx=5
    )
    tk.Button(
        button_frame,
        text="Extraction",
        command=create_copy,
    ).pack(side=tk.LEFT, padx=5)
    file_label.pack(pady=5)

    header_canvas.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
    scrollbar = tk.Scrollbar(list_frame, orient=tk.HORIZONTAL)
    scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
    header_canvas.configure(xscrollcommand=scrollbar.set)
    scrollbar.configure(command=header_canvas.xview)

    root.mainloop()


if __name__ == "__main__":
    main()
