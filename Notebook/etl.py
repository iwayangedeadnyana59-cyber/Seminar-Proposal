from pathlib import Path
import sqlite3
import pandas as pd
from openpyxl import load_workbook

BASE=Path(__file__).resolve().parent
DB=BASE/'akomodasi.db'
# Resolve files on every ETL run so newly registered units are included.
def source_files():
    from data_admin import get_property_codes
    allowed=set(get_property_codes())
    return {p.name:p for p in (BASE/'data').glob('*.xlsx') if p.stem.split('__')[0] in allowed}

FIELDS={'NO':'no','SOURCE':'source','CATEGORY':'category','DATE OF RSV':'reservation_date','NATIONALITY':'nationality','ROOM TYPE':'room_type','MEAL PLAN':'meal_plan','QTY':'qty','C/I':'checkin','C/O':'checkout','TOTAL NIGHT':'nights','LEAD TIME':'lead_time','TOTAL ROOM':'total_room','NET RATE':'net_rate','RECEIVE PAYOUT':'receive_payout','SELLING PRICE':'selling_price','AGENT COMM':'agent_comm','PLATFORM COMM':'platform_comm','TAX':'tax','PPH 21':'pph21','ADMIN':'admin','COMPANY TAX':'company_tax','MADHAVA REVENUE':'madhava_revenue'}
DATES=['reservation_date','checkin','checkout']
NUMS=['qty','nights','lead_time','total_room','net_rate','receive_payout','selling_price','agent_comm','platform_comm','tax','pph21','admin','company_tax','madhava_revenue']


def standardize_room_types(df):
    """Normalize UTU room names to its sole official room category.

    Keep the source spelling in room_type_raw for auditability. Other
    properties retain their original room-type labels.
    """
    if df is None or df.empty:
        return df
    out = df.copy()
    if 'room_type' not in out.columns:
        out['room_type'] = None
    if 'room_type_raw' not in out.columns:
        out['room_type_raw'] = out['room_type']
    else:
        out['room_type_raw'] = out['room_type_raw'].where(
            out['room_type_raw'].notna(), out['room_type']
        )
    prop = out.get('property', pd.Series('', index=out.index)).fillna('').astype(str).str.strip().str.upper()
    utu_mask = prop.eq('UTU')
    # UTU operates only one room category; even misspellings/blank labels
    # are standardized because the property has no alternative room type.
    out.loc[utu_mask, 'room_type'] = 'Deluxe Room with Terrace'
    return out

def extract():
    records=[]; audit=[]
    for filename,path in sorted(source_files().items()):
        unit=path.stem.split("__")[0]
        wb=load_workbook(path,read_only=True,data_only=True)
        for ws in wb:
            if ws.title.upper().strip() in {'ACC_SETTING','ACC_DATABASE','OTA COMMISSION','OTA COMISSION','OTA COMMISION','DRAFT NET RATE'}:continue
            rows=ws.iter_rows(values_only=True)
            header=None; count=0
            for idx,row in enumerate(rows,1):
                normalized=[str(v).strip().upper() if v is not None else '' for v in row]
                if 'DATE OF RSV' in normalized and 'SOURCE' in normalized and 'C/I' in normalized:
                    header={j:FIELDS[v] for j,v in enumerate(normalized) if v in FIELDS};continue
                if not header:continue
                d={name:row[j] if j<len(row) else None for j,name in header.items()}
                if not d.get('source') or not d.get('checkin') or not d.get('checkout'):continue
                if str(d.get('source')).strip().upper() in {'SOURCE','TOTAL','SUB TOTAL'}:continue
                d.update(property=unit,sheet=ws.title,excel_row=idx,source_file=path.name)
                records.append(d);count+=1
            audit.append({'property':unit,'sheet':ws.title,'rows_extracted':count})
        wb.close()
    df=pd.DataFrame(records)
    if df.empty:raise ValueError('Tidak ada reservasi terbaca. Periksa struktur header Excel.')
    for c in DATES:df[c]=pd.to_datetime(df[c],errors='coerce').dt.normalize()
    for c in NUMS:df[c]=pd.to_numeric(df[c],errors='coerce')
    df = standardize_room_types(df)
    df['stay_days']=(df['checkout']-df['checkin']).dt.days
    # Tidak mengasumsikan TOTAL ROOM sebagai room-nights; metrik okupansi perlu inventori kamar.
    df['valid_dates']=df['checkin'].notna() & df['checkout'].notna() & (df['stay_days']>0)
    df['quality_flag']=df['valid_dates'].map({True:'OK',False:'PERIKSA TANGGAL'})
    df=df.drop_duplicates(subset=['source_file','sheet','excel_row'])
    with sqlite3.connect(DB) as con:
        df.to_sql('reservations',con,if_exists='replace',index=False)
        pd.DataFrame(audit).to_sql('etl_audit',con,if_exists='replace',index=False)
    print('Database dibuat:',DB,'| baris:',len(df),'| perlu cek tanggal:',(~df.valid_dates).sum())
    print(pd.DataFrame(audit).groupby('property')['rows_extracted'].sum().to_string())
    return df

if __name__=='__main__':extract()
