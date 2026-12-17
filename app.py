"""バリアント病原性分類 更新調査 Webアプリ（Streamlit）"""
import datetime
import io

import pandas as pd
import streamlit as st

from variant_update import run

st.set_page_config(page_title='バリアント分類 更新調査', page_icon='🧬', layout='wide')
st.title('🧬 バリアント病原性分類 更新調査')
st.write('バリアント一覧のエクセルをアップロードすると、ClinVar の最新判定と、LitVar2・PubMed で見つかる'
         '症例報告・機能解析の論文を集めて、表との違いをまとめたエクセルを作ります。')

with st.expander('入力エクセルの形式と注意点'):
    st.markdown(
        '- 1行目が見出しで、`遺伝子` `転写産物` `HGVS_c` `HGVS_p` `ACMG` `ClinVar判定` の列を読みます（列の順番は自由）。\n'
        '- 同じ遺伝子・同じ HGVS_c の行は1バリアントとしてまとめて調べます。\n'
        '- HGVS_c が `c.` で始まらない行（CNV など）は自動検索の対象外です。\n'
        '- 遺伝子名と HGVS 表記だけが NCBI（ClinVar・PubMed・LitVar2）に送られます。患者 ID などは入れないでください。\n'
        '- アップロードしたファイルはサーバーに保存されません。\n'
        '- 論文の「種類」はタイトルからの自動推定です。採否は本文で確認してください。')

c1, c2 = st.columns(2)
since = c1.number_input('何年以降の論文を「最近」とみなすか', min_value=2000, max_value=2100,
                        value=datetime.date.today().year - 1, step=1)
api_key = c2.text_input('NCBI API キー（任意・入れると約3倍速）', type='password')

up = st.file_uploader('バリアント一覧（.xlsx）', type=['xlsx'])

if up and st.button('調査を開始', type='primary'):
    bar = st.progress(0.0, text='準備中…')

    def progress(i, n, text):
        bar.progress(min(i / max(n, 1), 1.0), text=f'{min(i + 1, n)}/{n}　{text}')

    try:
        wb, stats = run(io.BytesIO(up.getvalue()), since=int(since), api_key=api_key or None,
                        progress=progress, source_name=up.name)
    except Exception as e:  # noqa
        st.error(f'処理中にエラーが起きました: {e}')
        st.stop()
    bar.progress(1.0, text='完了')
    buf = io.BytesIO()
    wb.save(buf)
    st.session_state['result'] = (buf.getvalue(), stats, up.name)

if 'result' in st.session_state:
    data, stats, name = st.session_state['result']
    a, b, c = st.columns(3)
    a.metric('調べたバリアント', stats['variants'])
    b.metric('ClinVar 判定の変化', stats['changed'])
    c.metric('集めた論文', stats['papers'])
    fname = name.rsplit('.', 1)[0] + f'_update_{datetime.date.today().isoformat()}.xlsx'
    st.download_button('結果をダウンロード（.xlsx）', data, file_name=fname, type='primary',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    df = pd.DataFrame(stats['rows'])
    only = st.checkbox('変化・メモのあるものだけ表示', value=True)
    if only:
        df = df[(df['変化'] != '') | (df['メモ'] != '')]
    st.dataframe(df, use_container_width=True, hide_index=True)

st.caption('データ: NCBI ClinVar / PubMed（E-utilities）、LitVar2。研究・業務補助用で、診断の根拠には原典の確認が必要です。')
