#!/usr/bin/env python3
"""
Build T3_Candidate_Ranking_DRAFT.xlsm — a macro-enabled candidate-ranking
mock-up. openpyxl builds the sheets/formulas/formatting; a hand-generated
vbaProject.bin (see vbaproject.py) is injected for the one-click Reject macro.

Principle: the AI fills only plain readable facts; Excel does ALL scoring via
visible formulas that reference the Weights (DRAFT) control-panel tab.
"""
import datetime
import io
import re
import shutil
import zipfile

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from vbaproject import (GUID_WORKBOOK, GUID_WORKSHEET, build_vba_project)

OUT = 'T3_Candidate_Ranking_DRAFT.xlsm'
TODAY = datetime.date(2026, 7, 1)          # presentation date (matches session)

# sheet names + their VBA code names (must match the injected doc modules)
SH_WEIGHTS = 'Weights (DRAFT)'
SH_ALL = 'All Candidates (DRAFT)'
SH_NEW = 'New This Week (DRAFT)'
SH_TOP = 'Top This Month (DRAFT)'
SH_ARCHIVE = 'Archive (DRAFT)'
CODE = {SH_WEIGHTS: 'shWeights', SH_ALL: 'shAll', SH_NEW: 'shNew',
        SH_TOP: 'shTop', SH_ARCHIVE: 'shArchive'}

HEADERS = ['Candidate', 'Date Received', 'Work Authorized?', 'Domain Fit (1-3)',
           'Years Experience', 'CA Agency Exp?', 'Highest Degree', 'Credentials',
           'Fit Score', 'Credentials Score', 'CA Exp Score', 'Years Score',
           'Degree Bonus', 'TOTAL (0-100)', 'Status', 'Reject']
NCOL = len(HEADERS)                          # 16  (A..P)
STATUS_LIST = 'Not Reviewed,Earmarked,Top-Listed'

# ---- palette -------------------------------------------------------------
NAVY = '1F3864'
STEEL = '2E5496'
LIGHT = 'D9E1F2'
AMBER = 'FFF2CC'
GREY_FILL = 'D9D9D9'
GREY_FONT = '808080'
REJECT_FILL = 'C00000'
DRAFT_FILL = 'FFC000'

thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR_FONT = Font(bold=True, color='FFFFFF', size=11)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)


def q(sheet):
    """Quote a sheet name for use inside a formula."""
    return "'%s'" % sheet


# --------------------------------------------------------------------------
# seed data: Candidate, Date, WorkAuth, Fit, Years, CAExp, Degree, Creds, Status
# --------------------------------------------------------------------------
SEED = [
    ['Eilish McNulty', TODAY - datetime.timedelta(days=5), 'Yes', 3, 5, 'Yes',
     'BS Env Mgmt, Cal Poly', '', 'Earmarked'],
    ['[SAMPLE] Daniel Cruz', TODAY - datetime.timedelta(days=6), 'Yes', 3, 14,
     'Yes', 'MS Engineering', 'PE, PMP', 'Top-Listed'],
    ['[SAMPLE] Alex Kim', TODAY - datetime.timedelta(days=4), 'No', 2, 11, 'No',
     'BS Engineering', 'PE', 'Not Reviewed'],
]


def style_header(ws, row=1, ncol=NCOL, fill=STEEL):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HDR_FONT
        cell.fill = PatternFill('solid', fgColor=fill)
        cell.alignment = CENTER
        cell.border = BORDER


def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


# ==========================================================================
# TAB 1 — Weights (DRAFT)
# ==========================================================================
def build_weights(wb):
    ws = wb.active
    ws.title = SH_WEIGHTS
    ws.sheet_properties.codeName = CODE[SH_WEIGHTS]
    ws.sheet_view.showGridLines = False

    ws['A1'] = 'WEIGHTS (DRAFT)  —  scoring control panel'
    ws['A1'].font = Font(bold=True, size=16, color=NAVY)
    ws['A2'] = ('DRAFT — change any number here and every candidate score '
                'updates automatically.')
    ws['A2'].font = Font(italic=True, color=STEEL, size=10)

    # scoring weights ------------------------------------------------------
    ws['A4'] = 'Scoring weight'
    ws['B4'] = 'Points'
    ws['C4'] = 'Notes'
    style_header(ws, row=4, ncol=3, fill=STEEL)

    weights = [
        ('Domain Fit (CEQA/NEPA depth)', 35, 'FitMax', 'max points when fit = strong (3)'),
        ('Credentials', 30, 'CredMax', 'cap; points come from the sub-table below'),
        ('CA agency / utility experience', 15, 'CAMax', 'added when CA Agency Exp = Yes'),
        ('Years of experience (bonus)', 10, 'YearsMax', 'pure bonus, scales, never negative'),
        ('Advanced degree (bonus)', 10, 'DegreeMax', 'Master / MBA / PhD in Highest Degree'),
    ]
    r0 = 5
    for i, (label, pts, name, note) in enumerate(weights):
        r = r0 + i
        ws.cell(r, 1, label).font = Font(bold=True)
        c = ws.cell(r, 2, pts)
        c.fill = PatternFill('solid', fgColor=AMBER)
        c.alignment = CENTER
        c.border = BORDER
        c.font = Font(bold=True)
        ws.cell(r, 3, note).font = Font(italic=True, color=GREY_FONT, size=9)
        wb.defined_names.add(DefinedName(name, attr_text="%s!$B$%d" % (q(SH_WEIGHTS), r)))

    total_r = r0 + len(weights)
    ws.cell(total_r, 1, 'TOTAL (must equal 100)').font = Font(bold=True, color=NAVY)
    tc = ws.cell(total_r, 2, '=SUM(B%d:B%d)' % (r0, total_r - 1))
    tc.font = Font(bold=True)
    tc.alignment = CENTER
    tc.border = BORDER
    # red fill when the weights do not sum to 100
    ws.conditional_formatting.add(
        'B%d' % total_r,
        FormulaRule(formula=['$B$%d<>100' % total_r],
                    fill=PatternFill('solid', fgColor='FFC7CE'),
                    font=Font(color='9C0006', bold=True)))
    ws.conditional_formatting.add(
        'B%d' % total_r,
        FormulaRule(formula=['$B$%d=100' % total_r],
                    fill=PatternFill('solid', fgColor='C6EFCE'),
                    font=Font(color='006100', bold=True)))

    # credential sub-table -------------------------------------------------
    cr = total_r + 2
    ws.cell(cr, 1, 'Credential points  (Danielle sets these live)').font = \
        Font(bold=True, size=12, color=NAVY)
    hr = cr + 1
    ws.cell(hr, 1, 'Credential')
    ws.cell(hr, 2, 'Points')
    ws.cell(hr, 3, 'Matched in the free-text "Credentials" column via SEARCH')
    style_header(ws, row=hr, ncol=3, fill=NAVY)

    creds = [('PE', 'PE_pts'), ('PG', 'PG_pts'), ('PMP', 'PMP_pts'),
             ('QSD/QSP', 'QSDQSP_pts'), ('QISP', 'QISP_pts')]
    for i, (label, name) in enumerate(creds):
        r = hr + 1 + i
        ws.cell(r, 1, label).font = Font(bold=True)
        c = ws.cell(r, 2)                       # intentionally left blank / 0
        c.fill = PatternFill('solid', fgColor='FCE4D6')
        c.alignment = CENTER
        c.border = BORDER
        wb.defined_names.add(DefinedName(name, attr_text="%s!$B$%d" % (q(SH_WEIGHTS), r)))
    ws.cell(hr, 2).comment = Comment(
        'Credential points are intentionally left blank for Danielle to set '
        'in the meeting. Every Credentials Score updates the moment a number '
        'is typed here.', 'DRAFT')

    note_r = hr + 1 + len(creds) + 1
    ws.cell(note_r, 1,
            'Note: PE, PG, PMP, QSD/QSP and QISP start at 0 so nobody is '
            'ranked on credentials until Danielle sets the weights above.'
            ).font = Font(italic=True, color=STEEL)

    set_widths(ws, {'A': 40, 'B': 12, 'C': 52})
    ws.sheet_view.zoomScale = 110
    return ws


# ==========================================================================
# TAB 2 — All Candidates (DRAFT)  (master Excel Table)
# ==========================================================================
def score_formulas(r):
    """Return the six formula strings (I..N) for data row r, all referencing
    the Weights (DRAFT) named ranges."""
    H = '$H%d' % r
    return {
        9: '=CHOOSE($D%d,FitMax*0.4,FitMax*0.7,FitMax)' % r,                      # Fit
        10: ('=MIN(CredMax,'
             'ISNUMBER(SEARCH("PE",{h}))*PE_pts'
             '+ISNUMBER(SEARCH("PG",{h}))*PG_pts'
             '+ISNUMBER(SEARCH("PMP",{h}))*PMP_pts'
             '+(--(ISNUMBER(SEARCH("QSD",{h}))+ISNUMBER(SEARCH("QSP",{h}))>0))*QSDQSP_pts'
             '+ISNUMBER(SEARCH("QISP",{h}))*QISP_pts)').format(h=H),             # Cred
        11: '=IF($F%d="Yes",CAMax,0)' % r,                                        # CA
        12: '=MIN(YearsMax,$E%d/20*YearsMax)' % r,                                # Years
        13: '=IF(SUMPRODUCT(--ISNUMBER(SEARCH({{"Master","MBA","PhD"}},$G%d)))>0,DegreeMax,0)' % r,
        14: '=IF($C{r}="No",0,I{r}+J{r}+K{r}+L{r}+M{r})'.format(r=r),             # TOTAL
    }


def write_candidate_row(ws, r, data):
    name, date, auth, fit, years, caexp, degree, creds, status = data
    ws.cell(r, 1, name)
    dc = ws.cell(r, 2, date)
    dc.number_format = 'yyyy-mm-dd'
    ws.cell(r, 3, auth)
    ws.cell(r, 4, fit)
    ws.cell(r, 5, years)
    ws.cell(r, 6, caexp)
    ws.cell(r, 7, degree)
    ws.cell(r, 8, creds)
    for col, f in score_formulas(r).items():
        cell = ws.cell(r, col, f)
        cell.number_format = '0.0'
    ws.cell(r, 15, status)
    rj = ws.cell(r, 16, 'REJECT')
    rj.font = Font(bold=True, color='FFFFFF')
    rj.fill = PatternFill('solid', fgColor=REJECT_FILL)
    rj.alignment = CENTER
    for c in range(1, NCOL + 1):
        ws.cell(r, c).border = BORDER
    ws.cell(r, 3).alignment = CENTER
    ws.cell(r, 4).alignment = CENTER
    ws.cell(r, 6).alignment = CENTER


def add_validations(ws, last=200):
    dvs = [
        ('"Yes,No"', ['C']),
        ('"1,2,3"', ['D']),
        ('"Yes,No"', ['F']),
        ('"%s"' % STATUS_LIST, ['O']),
    ]
    for formula, cols in dvs:
        dv = DataValidation(type='list', formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        for col in cols:
            dv.add('%s2:%s%d' % (col, col, last))


def add_row_cf(ws, last=200):
    # grey-out an entire row when Work Authorized = "No" (auto-reject path)
    ws.conditional_formatting.add(
        'A2:P%d' % last,
        FormulaRule(formula=['$C2="No"'], stopIfTrue=True,
                    fill=PatternFill('solid', fgColor=GREY_FILL),
                    font=Font(color=GREY_FONT, italic=True)))
    # red-amber-green scale on TOTAL
    ws.conditional_formatting.add(
        'N2:N%d' % last,
        ColorScaleRule(start_type='num', start_value=0, start_color='F8696B',
                       mid_type='num', mid_value=50, mid_color='FFEB84',
                       end_type='num', end_value=100, end_color='63BE7B'))


def build_all(wb):
    ws = wb.create_sheet(SH_ALL)
    ws.sheet_properties.codeName = CODE[SH_ALL]
    ws.sheet_view.showGridLines = False

    for c, h in enumerate(HEADERS, 1):
        ws.cell(1, c, h)
    style_header(ws)
    ws.cell(1, 16).comment = Comment(
        'Double-click any REJECT cell to move that candidate to the '
        'Archive (DRAFT) tab (one-click reject macro).', 'DRAFT')

    last_row = 1 + len(SEED)
    for i, data in enumerate(SEED):
        write_candidate_row(ws, 2 + i, data)

    # real Excel Table -> AutoFilter on every column + sortable + banded
    tbl = Table(displayName='AllCandidates', ref='A1:%s%d' % (get_column_letter(NCOL), last_row))
    tbl.tableStyleInfo = TableStyleInfo(
        name='TableStyleMedium2', showRowStripes=True, showColumnStripes=False,
        showFirstColumn=False, showLastColumn=False)
    ws.add_table(tbl)

    add_validations(ws)
    add_row_cf(ws)

    widths = {'A': 22, 'B': 13, 'C': 13, 'D': 11, 'E': 11, 'F': 13, 'G': 22,
              'H': 18, 'I': 9, 'J': 11, 'K': 9, 'L': 9, 'M': 9, 'N': 12,
              'O': 13, 'P': 10}
    set_widths(ws, widths)
    ws.freeze_panes = 'A2'
    ws.sheet_view.zoomScale = 100
    return ws


# ==========================================================================
# TABS 3 & 4 — legacy-safe filtered mirrors (no dynamic arrays)
# ==========================================================================
def build_mirror(wb, title, window_days, note, display_rows=40, src_last=200):
    ws = wb.create_sheet(title)
    ws.sheet_properties.codeName = CODE[title]
    ws.sheet_view.showGridLines = False

    ws.cell(1, 1)  # ensure sheet exists
    # a note row above the header would break the Table ref; keep header at row 1
    for c, h in enumerate(HEADERS, 1):
        ws.cell(1, c, h)
    style_header(ws)

    allq = q(SH_ALL)
    # ---- helper column R: per-source-row ranking value ------------------
    # eligible = candidate present AND Date Received within the window.
    # value = TOTAL - ROW()*1E-5  (unique tiebreak, keeps original order);
    # non-eligible rows get -1 so they sort below every real candidate.
    for r in range(2, src_last + 1):
        f = ('=IF(AND({a}!$A{r}<>"",{a}!$B{r}>=TODAY()-{w}),'
             '{a}!$N{r}-ROW()*0.00001,-1)').format(a=allq, r=r, w=window_days)
        ws.cell(r, 18, f)                        # column R

    # ---- display rows: pull the i-th largest eligible candidate ----------
    for i in range(1, display_rows + 1):
        dr = 1 + i
        # T = i-th largest ranking value ; U = its position in the R range
        ws.cell(dr, 20, '=LARGE($R$2:$R$%d,%d)' % (src_last, i))          # col T
        ws.cell(dr, 21, '=IFERROR(MATCH($T%d,$R$2:$R$%d,0),0)' % (dr, src_last))  # col U
        for c in range(1, NCOL + 1):
            L = get_column_letter(c)
            f = ('=IF(OR($T{dr}<=-1,$U{dr}=0),"",'
                 'INDEX({a}!{L}$2:{L}${sl},$U{dr}))').format(
                     dr=dr, a=allq, L=L, sl=src_last)
            cell = ws.cell(dr, c, f)
            cell.border = BORDER
            if c == 2:
                cell.number_format = 'yyyy-mm-dd'
            elif c in (9, 10, 11, 12, 13, 14):
                cell.number_format = '0.0'
            if c == 16:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='808080')
                cell.alignment = CENTER

    last = 1 + display_rows
    ws.auto_filter.ref = 'A1:%s%d' % (get_column_letter(NCOL), last)
    # grey-out mirrored rows whose Work Authorized = "No"
    ws.conditional_formatting.add(
        'A2:P%d' % last,
        FormulaRule(formula=['$C2="No"'], stopIfTrue=True,
                    fill=PatternFill('solid', fgColor=GREY_FILL),
                    font=Font(color=GREY_FONT, italic=True)))
    ws.conditional_formatting.add(
        'N2:N%d' % last,
        ColorScaleRule(start_type='num', start_value=0, start_color='F8696B',
                       mid_type='num', mid_value=50, mid_color='FFEB84',
                       end_type='num', end_value=100, end_color='63BE7B'))

    for col in ('R', 'S', 'T', 'U'):
        ws.column_dimensions[col].hidden = True
    widths = {'A': 22, 'B': 13, 'C': 13, 'D': 11, 'E': 11, 'F': 13, 'G': 22,
              'H': 18, 'I': 9, 'J': 11, 'K': 9, 'L': 9, 'M': 9, 'N': 12,
              'O': 13, 'P': 10}
    set_widths(ws, widths)
    ws.freeze_panes = 'A2'
    # a small caption in a far, non-filtered cell
    cap = ws.cell(1, 23, note)
    cap.font = Font(italic=True, color=STEEL, size=9)
    return ws


# ==========================================================================
# TAB 5 — Archive (DRAFT)
# ==========================================================================
def build_archive(wb):
    ws = wb.create_sheet(SH_ARCHIVE)
    ws.sheet_properties.codeName = CODE[SH_ARCHIVE]
    ws.sheet_view.showGridLines = False
    for c, h in enumerate(HEADERS, 1):
        ws.cell(1, c, h)
    style_header(ws, fill=NAVY)
    ws.auto_filter.ref = 'A1:%s1' % get_column_letter(NCOL)
    ws.cell(1, 1).comment = Comment(
        'Rejected candidates land here automatically (values only) when you '
        'double-click their REJECT cell on All Candidates (DRAFT).', 'DRAFT')
    widths = {'A': 22, 'B': 13, 'C': 13, 'D': 11, 'E': 11, 'F': 13, 'G': 22,
              'H': 18, 'I': 9, 'J': 11, 'K': 9, 'L': 9, 'M': 9, 'N': 12,
              'O': 13, 'P': 10}
    set_widths(ws, widths)
    ws.freeze_panes = 'A2'
    return ws


# ==========================================================================
# VBA modules
# ==========================================================================
def doc_module(name, guid, body=''):
    attrs = ('Attribute VB_Name = "%s"\n'
             'Attribute VB_Base = "0%s"\n'
             'Attribute VB_GlobalNameSpace = False\n'
             'Attribute VB_Creatable = False\n'
             'Attribute VB_PredeclaredId = True\n'
             'Attribute VB_Exposed = True\n'
             'Attribute VB_TemplateDerived = False\n'
             'Attribute VB_Customizable = True\n') % (name, guid)
    return {'name': name, 'type': 'document', 'code': attrs + body}


REJECT_CODE = r'''Attribute VB_Name = "modReject"
Option Explicit

' ==========================================================================
' RejectCandidate  (DRAFT)
' One-click reject: moves the row of the active cell from
' "All Candidates (DRAFT)" to the next empty row on "Archive (DRAFT)",
' copying plain values (not formulas), then deletes it from the master list.
' Triggered by double-clicking a REJECT cell -- see the shAll code-behind.
' ==========================================================================
Public Sub RejectCandidate()
    Dim wsAll As Worksheet, wsArc As Worksheet
    Dim srcRow As Long, dstRow As Long
    Dim who As String

    Set wsAll = ThisWorkbook.Worksheets("All Candidates (DRAFT)")
    Set wsArc = ThisWorkbook.Worksheets("Archive (DRAFT)")

    srcRow = ActiveCell.Row
    If srcRow < 2 Then                       ' row 1 is the header
        MsgBox "Select a candidate row first.", vbInformation, "Reject"
        Exit Sub
    End If

    who = CStr(wsAll.Cells(srcRow, 1).Value)
    If Len(Trim(who)) = 0 Then Exit Sub      ' empty row -> nothing to do

    If MsgBox("Move '" & who & "' to the Archive (DRAFT) tab?", _
              vbQuestion + vbYesNo, "Reject Candidate") <> vbYes Then Exit Sub

    ' next empty Archive row (row 1 is the header)
    dstRow = wsArc.Cells(wsArc.Rows.Count, 1).End(xlUp).Row + 1
    If dstRow < 2 Then dstRow = 2

    ' copy columns A:P as static values, then remove from the master list
    wsArc.Range(wsArc.Cells(dstRow, 1), wsArc.Cells(dstRow, 16)).Value = _
        wsAll.Range(wsAll.Cells(srcRow, 1), wsAll.Cells(srcRow, 16)).Value
    wsAll.Rows(srcRow).Delete Shift:=xlUp

    Application.StatusBar = "'" & who & "' moved to Archive (DRAFT)."
End Sub
'''

SHALL_BODY = r'''Option Explicit

' Double-click a cell in the Reject column (column P) to send that
' candidate to the Archive. One double-click = one reject.
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Const REJECT_COL As Long = 16          ' column P
    If Target.Column = REJECT_COL And Target.Row >= 2 Then
        Cancel = True                      ' don't enter cell-edit mode
        RejectCandidate
    End If
End Sub
'''


def vba_modules():
    return [
        doc_module('ThisWorkbook', GUID_WORKBOOK),
        doc_module('shWeights', GUID_WORKSHEET),
        doc_module('shAll', GUID_WORKSHEET, SHALL_BODY),
        doc_module('shNew', GUID_WORKSHEET),
        doc_module('shTop', GUID_WORKSHEET),
        doc_module('shArchive', GUID_WORKSHEET),
        {'name': 'modReject', 'type': 'standard', 'code': REJECT_CODE},
    ]


# ==========================================================================
# assemble + inject VBA
# ==========================================================================
def inject_vba(xlsx_bytes, vba_bin, out_path):
    zin = zipfile.ZipFile(io.BytesIO(xlsx_bytes), 'r')
    names = zin.namelist()

    # 1. [Content_Types].xml -> macro-enabled main type + vbaProject default
    ct = zin.read('[Content_Types].xml').decode('utf-8')
    ct = ct.replace(
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
        'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
    if 'vbaProject' not in ct:
        ct = ct.replace(
            '</Types>',
            '<Default Extension="bin" '
            'ContentType="application/vnd.ms-office.vbaProject"/></Types>')

    # 2. workbook rels -> add the vbaProject relationship
    rels = zin.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    rels = rels.replace(
        '</Relationships>',
        '<Relationship Id="rIdVBA" '
        'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
        'Target="vbaProject.bin"/></Relationships>')

    # 3. workbook.xml -> workbook code name + recalc on load
    wbxml = zin.read('xl/workbook.xml').decode('utf-8')
    if '<workbookPr' in wbxml:
        wbxml = re.sub(r'<workbookPr', '<workbookPr codeName="ThisWorkbook"', wbxml, count=1)
    else:
        wbxml = wbxml.replace('</fileVersion>',
                              '</fileVersion><workbookPr codeName="ThisWorkbook"/>')
    if '<calcPr' in wbxml and 'fullCalcOnLoad' not in wbxml:
        wbxml = re.sub(r'<calcPr', '<calcPr fullCalcOnLoad="1"', wbxml, count=1)

    patched = {'[Content_Types].xml': ct.encode('utf-8'),
               'xl/_rels/workbook.xml.rels': rels.encode('utf-8'),
               'xl/workbook.xml': wbxml.encode('utf-8')}

    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            zout.writestr(n, patched.get(n, zin.read(n)))
        zout.writestr('xl/vbaProject.bin', vba_bin)
    zin.close()


def main():
    wb = openpyxl.Workbook()
    build_weights(wb)
    build_all(wb)
    build_mirror(wb, SH_NEW, 7,
                 'Live mirror of All Candidates (DRAFT): candidates received in '
                 'the last 7 days, sorted by TOTAL. Updates on recalculation.')
    build_mirror(wb, SH_TOP, 30,
                 'Live mirror of All Candidates (DRAFT): candidates received in '
                 'the last 30 days, sorted by TOTAL. Best of the month.')
    build_archive(wb)
    wb.properties.title = 'T3 Candidate Ranking (DRAFT)'
    wb.properties.creator = 'DRAFT mock-up'

    buf = io.BytesIO()
    wb.save(buf)

    vba_bin = build_vba_project('VBAProject', vba_modules())
    inject_vba(buf.getvalue(), vba_bin, OUT)
    print('wrote', OUT)


if __name__ == '__main__':
    main()
