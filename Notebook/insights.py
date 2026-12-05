"""Auditable strategy engine; reservation trends are NOT occupancy measurements."""
import pandas as pd

EXCLUDE=('walk in','walk-in','walkin','walk in guest')
def eligible(s):
    return ~s.fillna('').astype(str).str.strip().str.lower().isin(EXCLUDE)

def analyze(data,date_col,property_name,current_month,categories=None):
    d=data.loc[data.property.eq(property_name)].copy()
    if categories is not None:d=d[d.category.isin(categories)]
    d=d[d[date_col].notna()].copy()
    d['period']=d[date_col].dt.to_period('M')
    curr=pd.Period(current_month,'M'); prev=curr-1
    a=d[d.period.eq(curr) & eligible(d.source)]; b=d[d.period.eq(prev) & eligible(d.source)]
    na,nb=len(a),len(b)
    delta=100*(na/nb-1) if nb else None
    # All strategy triggers and comparisons exclude Walk In; general dashboard totals remain unchanged.
    aa=a[eligible(a.source)]; bb=b[eligible(b.source)]
    records=[]
    def add(priority,signal,action,kpi,reason,effort='Sedang'):
        records.append({'Prioritas':priority,'Temuan data':signal,'Analisis strategis':reason,
          'Tindakan yang disarankan':action,'Indikator evaluasi':kpi,'Upaya implementasi':effort})
    if nb==0:
        add('Verifikasi','Tidak tersedia record bulan pembanding',
            'Periksa kelengkapan impor, tanggal check-in, serta pemisahan data batal dan aktif sebelum membandingkan tren.',
            'Kelengkapan data dan status booking','Tanpa baseline, tren pertumbuhan tidak dapat ditafsirkan.')
    elif delta is not None and delta<=-10:
        add('Tinggi',f'Record reservasi non-Walk In turun {abs(delta):.1f}% ({nb} → {na})',
            'Susun kalender tanggal check-in dengan permintaan rendah, periksa ketersediaan inventori di OTA utama, dan uji promosi terbatas 7–14 hari pada tanggal tersebut. Hindari diskon menyeluruh sebelum memeriksa margin.',
            'Reservasi harian, room nights terjual, payout per room night',
            'Penurunan volume memerlukan pemeriksaan kanal, inventori dan harga; data ini belum membuktikan penyebabnya.')
    elif delta is not None and delta<0:
        add('Sedang',f'Record reservasi turun {abs(delta):.1f}% ({nb} → {na})',
            'Identifikasi tanggal dan tipe kamar yang melemah; uji perbaikan listing dan penawaran khusus hanya pada periode yang kekurangan permintaan.',
            'Reservasi per tanggal, konversi listing bila tersedia','Perubahan kecil belum tentu memerlukan diskon besar.')
    elif delta is not None:
        add('Pemantauan',f'Record reservasi naik {delta:.1f}% ({nb} → {na})',
            'Pertahankan distribusi OTA yang efektif, periksa apakah payout per reservasi juga meningkat, lalu uji peningkatan harga bertahap hanya pada tanggal dengan permintaan kuat.',
            'Receive Payout per record, room nights dan occupancy bila tersedia',
            'Pertumbuhan record tidak otomatis berarti occupancy maupun profit naik.')
    if len(aa) and len(bb):
        # OTA strategy excludes Walk In and generic direct channels.
        direct={'direct','direct booking','booking engine','website','whatsapp','phone','telephone'}
        oa=aa[~aa.source.fillna('').str.strip().str.lower().isin(direct)]
        ob=bb[~bb.source.fillna('').str.strip().str.lower().isin(direct)]
        sa=oa.groupby('source').size(); sb=ob.groupby('source').size()
        for channel in sb.sort_values(ascending=False).head(3).index:
            old=int(sb[channel]); new=int(sa.get(channel,0))
            if old>=3 and new<old*0.8:
                add('Tinggi' if new<old*.5 else 'Sedang',f'OTA {channel}: {old} → {new} reservasi ({(new/old-1)*100:.1f}%)',
                    f'Audit ketersediaan tanggal, rate parity, foto, deskripsi, kebijakan pembatalan dan posisi promosi di {channel}. Uji satu perubahan pada satu periode, lalu bandingkan performanya.',
                    f'Reservasi dan payout dari {channel}, biaya komisi jika tersedia',
                    'Kanal yang sebelumnya menghasilkan reservasi bermakna sedang melemah; penyebab belum dapat dipastikan.')
        if len(oa):
            top=oa.source.value_counts().index[0]
            count=int(oa.source.value_counts().iloc[0]); share=100*count/len(oa)
            if share>=55:
                add('Sedang',f'{top} menyumbang {share:.1f}% reservasi OTA/non-direct bulan ini',
                    f'Pertahankan visibilitas di {top}, tetapi diversifikasi secara bertahap melalui OTA kedua atau kanal direct yang terukur. Bandingkan payout bersih dan komisi sebelum mengalihkan anggaran.',
                    'Pangsa OTA terbesar, kontribusi payout dan biaya akuisisi',
                    'Ketergantungan pada satu kanal dapat meningkatkan risiko ketika algoritma atau biaya kanal berubah.')
        for col,label in [('receive_payout','Receive Payout'),('selling_price','Selling Price')]:
            x=pd.to_numeric(aa[col],errors='coerce'); y=pd.to_numeric(bb[col],errors='coerce')
            if x.notna().sum()>=3 and y.notna().sum()>=3 and y.mean()>0 and x.mean()<.9*y.mean():
                add('Sedang',f'Rata-rata {label} per reservasi turun {100*(1-x.mean()/y.mean()):.1f}%',
                    'Pisahkan perubahan karena lama menginap, tipe kamar dan diskon. Evaluasi penawaran minimum-stay atau upsell tipe kamar; hindari menaikkan harga tanpa memeriksa permintaan.',
                    f'{label} per reservasi, room nights, ADR jika tersedia',
                    'Nilai per booking berbeda dengan ADR; penurunan mungkin disebabkan perubahan campuran reservasi.')
    if len(aa)>=5:
        checkins=aa[aa.checkin.notna()].copy()
        if len(checkins)>=5:
            checkins['weekday']=checkins.checkin.dt.dayofweek
            weekday=int((checkins.weekday<5).sum()); weekend=len(checkins)-weekday
            # Signal only: number of weekdays/weekends differs, not occupancy inference.
            if weekday<weekend:
                add('Eksperimen',f'Check-in weekday {weekday} vs weekend {weekend} pada reservasi non-Walk In',
                    'Uji paket weekday yang menambah nilai (misalnya late checkout atau minimum 2 malam) pada tanggal low-demand; jangan menyimpulkan occupancy weekday rendah hanya dari check-in.',
                    'Room nights per hari, pickup weekday dan payout per stay',
                    'Pola check-in mengindikasikan area untuk diuji, bukan bukti okupansi harian.', 'Rendah')
    if not records:
        add('Verifikasi','Sinyal strategi belum cukup kuat','Lengkapi data beberapa bulan dan audit status reservasi sebelum membuat intervensi harga.','Kelengkapan data, status pembatalan','Sampel terlalu terbatas untuk rekomendasi khusus.')
    priority={'Tinggi':0,'Sedang':1,'Eksperimen':2,'Pemantauan':3,'Verifikasi':4}
    records.sort(key=lambda r:priority.get(r['Prioritas'],9))
    summary={'current':na,'previous':nb,'delta_pct':delta,'month':str(curr),'previous_month':str(prev),
             'non_walkin_current':len(aa),'non_walkin_previous':len(bb)}
    return summary,pd.DataFrame(records)
