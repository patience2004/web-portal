from flask import Flask, render_template, request, send_file, flash, redirect, url_for
import os
from pathlib import Path
import shutil
from datetime import datetime
import pdfplumber
import pandas as pd
import matplotlib.pyplot as plt
import re
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io
import plotly.express as px
import traceback

import matplotlib
matplotlib.use('Agg')

app = Flask(__name__)
app.secret_key = "isro_2026"

UPLOAD_FOLDER = "uploads"
OUTPUTS_FOLDER = "outputs"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUTS_FOLDER, exist_ok=True)

def safe_cleanup_folder(folder_path):
    if not folder_path.exists():
        return
    for root, dirs, files in os.walk(folder_path, topdown=False):
        for name in files:
            file_path = Path(root) / name
            try:
                file_path.unlink()
            except:
                pass
        for name in dirs:
            try:
                (Path(root) / name).rmdir()
            except:
                pass
    try:
        folder_path.rmdir()
    except:
        pass

@app.route('/', methods=['GET', 'POST'])
def index():
    download_file = None

    if request.method == 'POST':
        from_date_str = request.form['from_date']
        to_date_str = request.form['to_date']
        selected_satellite = request.form['satellite'].upper()

        files = request.files.getlist('folder')
        if not files:
            flash("Please select a folder containing PDF reports.", "danger")
            return redirect(url_for('index'))

        session_folder = Path(UPLOAD_FOLDER) / "pdfs"
        safe_cleanup_folder(session_folder)
        session_folder.mkdir(parents=True, exist_ok=True)

        saved_count = 0
        for file in files:
            if file.filename and file.filename.lower().endswith('.pdf'):
                clean_name = file.filename.split('/')[-1]
                file.save(session_folder / clean_name)
                saved_count += 1

        if saved_count == 0:
            flash("No PDF files were found in the uploaded folder.", "danger")
            return redirect(url_for('index'))

        try:
            pdf_folder = session_folder
            pdf_files = list(pdf_folder.rglob("*.pdf"))

            def detect_satellite_name(pdf_files):
                names = set()
                for fname in pdf_files[:5]:
                    try:
                        with pdfplumber.open(fname) as pdf:
                            text = ' '.join([page.extract_text() or '' for page in pdf.pages])
                        m = re.search(r'Satellite:(\S+)', text, re.IGNORECASE)
                        if m:
                            names.add(m.group(1).strip().upper())
                    except:
                        continue
                if len(names) == 1:
                    return list(names)[0]
                elif len(names) > 1:
                    return sorted(names)[0]
                return None

            detected_satellite = detect_satellite_name(pdf_files)

            if detected_satellite is None:
                flash("Unable to detect satellite name from PDF reports. Please verify the files.", "danger")
                return redirect(url_for('index'))

            if selected_satellite != detected_satellite:
                flash(
                    f"<strong>Satellite mismatch detected.</strong><br><br>"
                    f"Detected: <strong>{detected_satellite}</strong><br>"
                    f"Selected: <strong>{selected_satellite}</strong><br><br>"
                    f"Please select the correct satellite for accurate analysis.",
                    "danger"
                )
                return redirect(url_for('index'))

            all_data = []
            available_dates = []
            for fname in pdf_files:
                try:
                    with pdfplumber.open(fname) as pdf:
                        lines = [l for p in pdf.pages for l in (p.extract_text() or '').split('\n')]
                    full_text = ' '.join(lines)

                    m = re.search(r'DateOfPass:(\d+-[A-Z]+-\d+).*DumpOrbit:(\d+).*QualifiedChainId:(\S+)', full_text)
                    if not m:
                        continue

                    date_str = m.group(1)
                    date = datetime.strptime(date_str, '%d-%b-%Y')
                    available_dates.append(date)

                    orbit = m.group(2)
                    chain = m.group(3).strip()

                    if 'No Data is Available' in full_text:
                        all_data.append([date, int(orbit), chain, '', 0, 0, 0, 0])
                        continue

                    errs = {}
                    table = False
                    all_cids_digits = True
                    for l in lines:
                        if 'SegOn' in l:
                            table = True
                            continue
                        if table and l.startswith('S'):
                            t = l.split()
                            if len(t) >= 13:
                                t[3] += t[4]
                                t.pop(4)
                            if len(t) >= 12:
                                cid = t[10]
                                unc = int(t[8])
                                cor = int(t[9])
                                if not cid.isdigit():
                                    all_cids_digits = False
                                errs.setdefault(cid, [0, 0])
                                errs[cid][0] += unc
                                errs[cid][1] += cor

                    if all_cids_digits:
                        m_unc = sum(v[0] for v in errs.values())
                        m_cor = sum(v[1] for v in errs.values())
                        bkp = ''
                        b_unc = b_cor = 0
                    else:
                        bkp = next((c for c in errs if c != chain), '')
                        m_unc, m_cor = errs.get(chain, [0, 0])
                        b_unc, b_cor = errs.get(bkp, [0, 0])

                    all_data.append([date, int(orbit), chain, bkp, m_unc, b_unc, m_cor, b_cor])

                except Exception as e:
                    print(f"Error processing {fname.name}: {e}")
                    continue

            if not available_dates:
                flash("No valid data extracted from PDFs.", "danger")
                return redirect(url_for('index'))

            selected_from = datetime.strptime(from_date_str, '%Y-%m-%d').date()
            selected_to = datetime.strptime(to_date_str, '%Y-%m-%d').date()
            min_date = min(available_dates).date()
            max_date = max(available_dates).date()

            if selected_from < min_date or selected_to > max_date:
                flash(
                    f"<strong>Date range exceeds available data.</strong><br><br>"
                    f"Selected: <strong>{selected_from} to {selected_to}</strong><br>"
                    f"Available: <strong>{min_date} to {max_date}</strong><br><br>"
                    f"Please adjust the date range.",
                    "warning"
                )
                return redirect(url_for('index'))

            filtered_data = [row for row in all_data if selected_from <= row[0].date() <= selected_to]
            if not filtered_data:
                flash("No data found in the selected date range.", "danger")
                return redirect(url_for('index'))

            df = pd.DataFrame(filtered_data, columns=[
                'Date', 'Orbit', 'Main Chain', 'Backup Chain',
                'RS Uncorrectable (main)', 'RS Uncorrectable (Backup)',
                'RS correctable (main)', 'RS correctable (Back up)'
            ])
            df['RS Un correctable Threshold taken'] = 100
            df['RS Correctable errors threshold taken'] = 1000
            df = df.sort_values('Date').reset_index(drop=True)

            satellite_name = detected_satellite
            output_folder = pdf_folder.parent / f"pdfs_{satellite_name}_output"
            output_folder.mkdir(parents=True, exist_ok=True)

            excel_base = f"{satellite_name}_Analysis.xlsx"
            excel_file = output_folder / excel_base
            counter = 1
            while excel_file.exists():
                excel_file = output_folder / f"{satellite_name}_Analysis_{counter}.xlsx"
                counter += 1

            def make_pie_with_table(title, with_error, without_error):
                if with_error + without_error == 0:
                    return None
                fig = plt.figure(figsize=(10, 12))
                gs = fig.add_gridspec(2, 1, height_ratios=[4, 1])
                ax1 = fig.add_subplot(gs[0])

                labels = ['With Error', 'Without Error']
                values = [with_error, without_error]
                colors = ['#cc3333', '#33cc33']

                wedges, texts, autotexts = ax1.pie(
                    values,
                    labels=labels,
                    autopct='%1.1f%%',
                    startangle=90,
                    colors=colors,
                    textprops={'fontsize': 16, 'fontweight': 'bold', 'color': 'white'},
                    labeldistance=1.1,
                    pctdistance=0.6
                )

                for autotext in autotexts:
                    autotext.set_color('white')
                    autotext.set_fontsize(18)
                    autotext.set_fontweight('bold')

                ax1.set_title(title, fontsize=20, fontweight='bold', pad=30)

                ax2 = fig.add_subplot(gs[1])
                ax2.table(
                    cellText=[['With Error', with_error], ['Without Error', without_error]],
                    colLabels=['Category', 'Count'],
                    loc='center',
                    cellLoc='center',
                    cellColours=[['#ffcccc', '#ccffcc']] * 2
                )
                ax2.axis('off')

                buf = io.BytesIO()
                plt.savefig(buf, format='png', bbox_inches='tight', dpi=150)
                plt.close(fig)
                buf.seek(0)
                return buf

            def make_donut_chart(labels, sizes, title):
                if sum(sizes) == 0:
                    return None
                fig, ax = plt.subplots(figsize=(12, 12))
                colors = plt.cm.Set3(range(len(sizes)))
                ax.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=90, pctdistance=0.85, colors=colors,
                       textprops={'fontsize': 16, 'fontweight': 'bold'})
                centre_circle = plt.Circle((0,0), 0.70, fc='white')
                ax.add_artist(centre_circle)
                ax.set_title(title, fontsize=24, fontweight='bold', pad=40)
                buf = io.BytesIO()
                plt.savefig(buf, format='png', bbox_inches='tight', dpi=150)
                plt.close(fig)
                buf.seek(0)
                return buf

            image_buffers = []
            chains = sorted(set([c for c in df['Main Chain'].dropna().tolist() + df['Backup Chain'].dropna().tolist() if c.strip()]))
            util_dict = {}
            for chain in chains:
                main_cnt = len(df[df['Main Chain'] == chain])
                backup_cnt = len(df[df['Backup Chain'] == chain])
                utilized = main_cnt + backup_cnt
                main_err = len(df[(df['Main Chain'] == chain) & (df['RS Uncorrectable (main)'] > 100)])
                backup_err = len(df[(df['Backup Chain'] == chain) & (df['RS Uncorrectable (Backup)'] > 100)])
                errors = main_err + backup_err
                without = utilized - errors
                perc = errors / utilized * 100 if utilized else 0

                util_dict[chain] = {
                    'utilized': utilized,
                    'errors': errors,        
                    'without': without,
                    'perc': perc
                }

            total_util = sum(v['utilized'] for v in util_dict.values())

            donut_labels = [f"{c} ({util_dict[c]['utilized']})" for c in chains]
            donut_sizes = [util_dict[c]['utilized'] for c in chains]
            donut_buf = make_donut_chart(donut_labels, donut_sizes, "Chain Utilization")
            if donut_buf:
                image_buffers.append((donut_buf, 'Donut Chart'))

            sun_data = []
            for chain in util_dict:
                chain_label = f"{chain}"
                if util_dict[chain]['errors'] > 0:
                    sun_data.append({'Chain_ID': chain_label, 'Status': "With Errors", 'Count': util_dict[chain]['errors']})
                if util_dict[chain]['without'] > 0:
                    sun_data.append({'Chain_ID': chain_label, 'Status': "Without Errors", 'Count': util_dict[chain]['without']})

            sun_df = pd.DataFrame(sun_data)

            fig = px.sunburst(
                sun_df,
                path=['Chain_ID', 'Status'],
                values='Count',
                branchvalues="total",
                color_discrete_sequence=px.colors.qualitative.Set3
            )

            trace = fig.data[0]
            labels = trace['labels']
            parents = trace['parents']
            values = trace['values']
            new_text = []
            for i in range(len(labels)):
                label = labels[i]
                parent = parents[i]
                value = values[i]
                if parent == '':
                    percentage = value / total_util * 100 if total_util else 0
                    formatted_label = f"{label} ({percentage:.0f}%)"
                    new_text.append(formatted_label)
                elif parent in util_dict:
                    chain_utilized = util_dict[parent]['utilized']
                    percentage = value / chain_utilized * 100 if chain_utilized else 0
                    formatted_label = f"{label}<br>{percentage:.0f}%"
                    new_text.append(formatted_label)
                else:
                    new_text.append(label)

            fig.update_traces(
                text=new_text,
                textinfo='text',
                textfont_size=10,
                insidetextorientation='radial'
            )

            fig.update_layout(
                margin=dict(t=100, b=20, l=20, r=20),
                uniformtext=dict(minsize=8, mode='show'),
                title={
                    'text': '<b>Chain Utilization (Inner Ring) &<br>Chain Performance w.r.t Uncorrectable Errors >100 (Outer Ring)</b>',
                    'y': 0.95,
                    'x': 0.5,
                    'xanchor': 'center',
                    'yanchor': 'top',
                    'font': dict(size=14)
                }
            )

            sun_buf = io.BytesIO()
            fig.write_image(sun_buf, format='png', width=1000, height=1000, scale=2)
            sun_buf.seek(0)
            image_buffers.append((sun_buf, 'Chain Performance Sunburst'))

            pie_titles = [
                ('Correctable Error analysis (Main chain) Threshold:1000', (df['RS correctable (main)'] > 1000).sum()),
                ('Un Correctable Error analysis (Main chain) Threshold:100', (df['RS Uncorrectable (main)'] > 100).sum()),
                ('Un Correctable Error analysis (Main chain) Threshold:1000', (df['RS Uncorrectable (main)'] > 1000).sum()),
                ('Correctable Error analysis (Back up chain) Threshold:1000', (df['RS correctable (Back up)'] > 1000).sum()),
                ('Un Correctable Error analysis (Back up chain) Threshold:100', (df['RS Uncorrectable (Backup)'] > 100).sum()),
                ('Un Correctable Error analysis (Back up chain) Threshold:1000', (df['RS Uncorrectable (Backup)'] > 1000).sum()),
            ]
            for title, with_error_count in pie_titles:
                without_error = len(df) - with_error_count
                buf = make_pie_with_table(title, with_error_count, without_error)
                if buf:
                    image_buffers.append((buf, title))

            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                 top=Side(style='thin'), bottom=Side(style='thin'))

            with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Data')
                wb = writer.book
                ws = writer.sheets['Data']

                for col_idx in range(1, len(df.columns) + 1):
                    cell = ws.cell(row=1, column=col_idx)
                    cell.font = Font(bold=True, size=14, color="FFFFFF")
                    cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.border = thin_border

                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
                    for cell in row:
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                        cell.border = thin_border
                        cell.font = Font(size=12)
                        if cell.column_letter == 'A':
                            cell.number_format = 'DD-MMM-YYYY'
                            cell.font = Font(size=13, bold=True)
                        elif any(k in str(ws.cell(1, cell.column).value or '').lower() for k in ['correctable', 'uncorrectable']):
                            cell.number_format = '#,##0'

                for col_idx, _ in enumerate(df.columns, 1):
                    col_letter = get_column_letter(col_idx)
                    max_length = max(len(str(cell.value or '')) for cell in ws[col_letter])
                    ws.column_dimensions[col_letter].width = min(max_length + 6, 50)

                for row in range(1, ws.max_row + 1):
                    ws.row_dimensions[row].height = 22

                ws_util = wb.create_sheet('Chain Utilization')
                ws_util.append(['Chain ID', 'Times Utilized', 'Passes With Errors (>100)', 'Passes Without Errors', '% Error Rate'])
                for chain in chains:
                    u = util_dict[chain]
                    ws_util.append([chain, u['utilized'], u['errors'], u['without'], round(u['perc'], 2)])
                ws_util.append(['TOTAL', total_util, sum(u['errors'] for u in util_dict.values()), '', ''])

            wb = load_workbook(excel_file)
            for name in ['Slide_Main_Error', 'Slide_Backup_Error', 'Sunburst Chart']:
                if name not in wb.sheetnames:
                    wb.create_sheet(name)

            row_pos = {'Slide_Main_Error': 1, 'Slide_Backup_Error': 1, 'Sunburst Chart': 1}
            for buf, title in image_buffers:
                img = Image(buf)
                img.width = 800
                img.height = 600
                if 'Main' in title:
                    wb['Slide_Main_Error'].add_image(img, f"A{row_pos['Slide_Main_Error']}")
                    row_pos['Slide_Main_Error'] += 60
                elif 'Backup' in title or 'Back up' in title:
                    wb['Slide_Backup_Error'].add_image(img, f"A{row_pos['Slide_Backup_Error']}")
                    row_pos['Slide_Backup_Error'] += 60
                elif 'Donut' in title:
                    wb['Chain Utilization'].add_image(img, "A15")
                elif 'Sunburst' in title:
                    wb['Sunburst Chart'].add_image(img, "A1")

            ws_sun = wb['Sunburst Chart']
            start_row = 70
            headers = ['Chain', 'Status', 'Count', 'Chain Utilization %']
            for c_idx, h in enumerate(headers, 1):
                cell = ws_sun.cell(start_row, c_idx, value=h)
                cell.font = Font(bold=True, size=12)
                cell.alignment = Alignment(horizontal='center')
                cell.fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
                cell.border = thin_border

            data_row = start_row + 1
            for chain in util_dict:
                chain_perc = int(round(util_dict[chain]['utilized'] / total_util * 100, 0)) if total_util else 0
                err_perc = int(round(util_dict[chain]['perc'], 0))
                without_perc = int(round((util_dict[chain]['without'] / util_dict[chain]['utilized']) * 100, 0)) if util_dict[chain]['utilized'] else 0

                if util_dict[chain]['errors'] > 0:
                    ws_sun.cell(data_row, 1).value = chain
                    ws_sun.cell(data_row, 2).value = f"With Errors ({err_perc}%)"
                    ws_sun.cell(data_row, 3).value = util_dict[chain]['errors']
                    ws_sun.cell(data_row, 4).value = f"{chain_perc}%"
                    data_row += 1
                if util_dict[chain]['without'] > 0:
                    ws_sun.cell(data_row, 1).value = chain
                    ws_sun.cell(data_row, 2).value = f"Without Errors ({without_perc}%)"
                    ws_sun.cell(data_row, 3).value = util_dict[chain]['without']
                    ws_sun.cell(data_row, 4).value = f"{chain_perc}%"
                    data_row += 1

            for r in range(start_row + 1, data_row):
                for c in range(1, 5):
                    cell = ws_sun.cell(r, c)
                    cell.alignment = Alignment(horizontal='center')
                    cell.border = thin_border

            for c_idx in range(1, 5):
                col_letter = get_column_letter(c_idx)
                max_length = max(len(str(ws_sun.cell(r, c_idx).value or "")) for r in range(start_row, data_row))
                ws_sun.column_dimensions[col_letter].width = max_length + 4

            wb.save(excel_file)

            final_name = excel_file.name
            download_path = Path(OUTPUTS_FOLDER) / final_name
            shutil.copy(excel_file, download_path)

            flash(f"Analysis completed successfully!<br>"
                  f"Satellite: <strong>{detected_satellite}</strong><br>"
                  f"Date range: {selected_from} to {selected_to}<br>"
                  f"Total passes analyzed: {len(df)}<br>"
                  f"Report is ready!", "success")
            download_file = final_name

        except Exception as e:
            flash(f"Error: {str(e)}", "danger")
            print(traceback.format_exc())

    return render_template('index.html', download_file=download_file)

@app.route('/download/<filename>')
def download(filename):
    file_path = Path(OUTPUTS_FOLDER) / filename
    if file_path.exists():
        return send_file(str(file_path), as_attachment=True, download_name=filename,
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    flash("File not found.", "danger")
    return redirect(url_for('index'))

if __name__ == '__main__':
    app.run(debug=True, use_reloader=False, port=5000)