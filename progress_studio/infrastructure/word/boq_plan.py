"""Editable Word presentation of the reviewed BOQ report lines."""
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from progress_studio.infrastructure.word.payment_plan import styles, table, add_row
from progress_studio.services.boq_word_report import display_number


def render(path, plan, *, cumulative, check_cancel):
    review = plan.catalog.review
    kind = 'Cumulative' if cumulative else 'Period'
    title = kind + ' BOQ Payment Plan Report'
    if hasattr(review, 'source_kind'):
        title += ' — Adjusted Plan'
    doc = Document()
    styles(doc)
    doc.core_properties.title = title
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(1.65)
    section.header.paragraphs[0].text = review.sources[0][0].stem + '    /    BOQ payment planning'
    footer = section.footer.paragraphs[0]
    footer.text = kind + ' BOQ payment plan    /    '
    page = OxmlElement('w:fldSimple')
    page.set(qn('w:instr'), 'PAGE')
    footer._p.append(page)
    doc.add_paragraph(title, 'Title')
    doc.add_paragraph('Report source: ' + plan.catalog.source_kind, 'Source note')
    if hasattr(review, 'source_kind'):
        doc.add_paragraph('Reviewed adjusted cumulative inputs and saved results; original Mapping remains separate. '
                          'Cache consistency is verified, but recalculation time cannot be guaranteed. '
                          'Totals retain signed negative movements and count the full selected scope.', 'Source note')
    doc.add_paragraph(f'{len(plan.details)} selected rows cover {plan.count} of '
                      f'{len(plan.catalog.entries)} BOQ items across {len(review.projection.periods)} periods.')
    doc.add_paragraph(f'Selected basis {display_number(plan.total.amount)}    /    Project BOQ basis '
                      f'{display_number(plan.catalog.root.amount)}    /    Coverage {display_number(plan.coverage, True)}')
    doc.add_paragraph('Planned amounts use the BOQ source monetary unit. Included detail is counted within its '
                      'selected ancestor. Known contributions can cover part of an incomplete scope.')
    doc.add_paragraph('Active rows only' if plan.active_only else 'All selected rows', 'Source note')
    if cumulative:
        doc.add_paragraph('A dash marked Still complete carries the preceding exact completion forward. '
                          'The scope register records the corresponding BOQ basis.')
    doc.add_heading('Reviewed sources', 1)
    for source, revision in review.sources:
        doc.add_paragraph(f'{source.name}   /   SHA-256 {revision}', 'Source note')
    for issue in review.projection.diagnostics:
        if issue.code in ('SourceRevision', 'AdjustedSource'):
            doc.add_paragraph(issue.detail, 'Source note')
    doc.add_heading('Selected BOQ work', 1)
    register = table(doc, ('BOQ work', 'Scope', 'BOQ basis'), (9, 4.5, 4.2))
    for detail in plan.details:
        check_cancel()
        row = detail.row
        role = 'Included in ' + (detail.ancestor.wbs or detail.ancestor.name) if detail.ancestor else 'Counted'
        add_row(register, ((row.wbs + '  ' + row.name).strip(), role, display_number(row.amount)))
    omissions = []
    for index in range(len(review.projection.periods)):
        check_cancel()
        heading = plan.period_title(index)
        doc.add_page_break()
        doc.add_heading(heading, 1)
        page = plan.page(index, cumulative)
        if not page.details:
            doc.add_paragraph('No payment activity')
        if page.diagnostics:
            omissions.append((heading, page.diagnostics))
            doc.add_paragraph(f'Selected rows with unavailable period amounts: {len(page.diagnostics)}. '
                              'See source notes at the end.', 'Source note')
        grid = table(doc, ('BOQ work  /  ' + review.projection.periods[index], 'Status', 'Requirement', 'Planned amount'),
                     (7.15, 3.75, 2.85, 3.95))
        for position, line in enumerate((*page.details, *page.totals)):
            check_cancel()
            total = position >= len(page.details)
            add_row(grid, line, 'Table total' if total else 'Table text', 'E5F0ED' if total else None,
                    keep=position in (len(page.details)-1, len(page.details)))
    if omissions:
        doc.add_page_break()
        doc.add_heading('Source notes — unavailable period amounts', 1)
        for heading, notes in omissions:
            doc.add_heading(heading, 2)
            for note in notes:
                check_cancel()
                doc.add_paragraph(note, 'Source note')
    doc.save(path)
