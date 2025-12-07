# core/exports.py

import pandas as pd
from io import BytesIO
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.drawing.image import Image as XLImage
from datetime import datetime
import base64


def create_excel_file(df, tournament_name, logo_path=None):
    """
    Export fixtures/standings/brackets into a styled Excel file.
    Adds tournament title as a merged header.
    Optionally embeds a logo.
    """
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Fixtures")

        wb = writer.book
        ws = wb["Fixtures"]

        # Insert tournament name as header
        ws.insert_rows(1)
        ws.merge_cells(start_row=1, start_column=1,
                       end_row=1, end_column=len(df.columns))
        cell = ws.cell(row=1, column=1)
        cell.value = tournament_name
        cell.font = Font(size=14, bold=True)
        cell.alignment = Alignment(horizontal="center")

        # Insert logo if provided
        if logo_path:
            try:
                img = XLImage(logo_path)
                img.height = 80
                img.width = 80
                ws.add_image(img, "A2")
            except Exception as e:
                print("Logo insertion failed:", e)

    output.seek(0)
    return output


def create_bracket_html(df):
    """
    Very simple bracket HTML generator.
    Takes the KO part of the DataFrame and turns it into a clean HTML block.
    """
    ko_df = df[df["Stage"] == "Knockout"].copy()

    html = """
    <html>
    <head>
    <style>
        body { font-family: Arial; padding: 20px; }
        .round { margin-bottom: 30px; }
        .match { padding: 8px; border: 1px solid #ccc; margin-bottom: 8px;
                 border-radius: 6px; width: 300px; }
        .title { font-weight: bold; font-size: 18px; margin-bottom: 10px; }
    </style>
    </head>
    <body>
    """

    for rnd in sorted(ko_df["KORound"].unique()):
        html += f'<div class="round"><div class="title">{rnd}</div>'
        subset = ko_df[ko_df["KORound"] == rnd]

        for _, row in subset.iterrows():
            html += f"""
            <div class="match">
                <div><b>{row['Home']}</b> vs <b>{row['Away']}</b></div>
                <div>{row['Date']} @ {row['Time']} | {row['Court']}</div>
            </div>
            """
        html += "</div>"

    html += "</body></html>"
    return html
