"""Expand the template's combined batch attributes after all report totals are final."""
import re
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

HEADERS = ('تاریخ تولید', 'تاریخ انقضا', 'شماره کیفی', 'سازنده', 'عرضه کننده', 'رسید موقت', 'شماره آمادگی')

def key(text):
    return re.sub(r'[\s\u200c\u200f]+', '', text.translate(str.maketrans('يك', 'یک')))

FIELDS = {key(h): i for i, h in enumerate(HEADERS)}
FIELDS.update({key(k): i for k, i in [('شماره آزمایشگاه', 2), ('شماره رسید موقت', 5), ('شماره فرم آمادگی', 6), ('شماره فرم اعلام آمادگی', 6)]})
# A comma within a value is not a field separator unless followed by a label.
LABEL = re.compile(r'(?:^|[,،;؛\n])\s*([^:,،;؛\n：=]+?)\s*[:：=]\s*')

def parse(raw):
    values = [dict() for _ in HEADERS]; matches = list(LABEL.finditer(raw)); unknown = not matches or bool(raw[:matches[0].start()].strip())
    for i, match in enumerate(matches):
        value = raw[match.end():matches[i+1].start() if i+1<len(matches) else len(raw)].strip()
        field = FIELDS.get(key(match[1]))
        if field is None: unknown = True
        elif value and value != '—': values[field][value] = None
    return ['، '.join(v) or None for v in values], unknown

def expand(sheet, col):
    if col == 12:
        sheet.insert_cols(13, 6)
        for old,new in [('M','S'),('N','T')]:sheet.column_dimensions[new].width=sheet.column_dimensions[old].width
    for j,width in enumerate((17,17,18,30,30,18,18),col):sheet.column_dimensions[get_column_letter(j)].width=width
    for i in range(3,sheet.max_row+1):
        ref=sheet.cell(i,col); raw=ref.value; style=ref._style
        if raw is None: continue
        unknown=False
        if i==3: values=HEADERS
        elif raw=='—': values=[None]*7
        else: values,unknown=parse(raw)
        for j,value in enumerate(values,col):
            c=sheet.cell(i,j); c._style=style; c.value=value
            if value is not None:c.data_type='s'
        if unknown:ref.comment=Comment(raw,'Rahkaran')
