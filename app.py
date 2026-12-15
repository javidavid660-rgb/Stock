import io
import contextlib

import pandas as pd
import streamlit as st

import stock_analyzer as sa

st.set_page_config(page_title="Stock Earnings Analyzer", layout="wide")
st.title("📈 Stock Earnings Analyzer")

raw = st.text_input("Тикеры через запятую", "AAPL, MSFT")
run = st.button("Анализировать", type="primary")

if run:
    tickers = [t.strip().upper() for t in raw.split(",") if t.strip()]
    if not tickers:
        st.warning("Введите хотя бы один тикер.")
    results, predictions = {}, {}

    for t in tickers:
        st.header(t)
        try:
            with st.spinner(f"Загружаю данные {t}..."):
                with contextlib.redirect_stdout(io.StringIO()):
                    df, pred_df, pred_q = sa.analyze_ticker(t)
                    price, as_of = sa.get_current_price(t)
            results[t] = df
            show = df.drop(columns=["eps_beat_pct"]).rename(columns=sa.COLUMN_RENAME_MAP)
            st.subheader("Таблица по кварталам")
            st.dataframe(show, use_container_width=True, hide_index=True)
            if pred_df is not None:
                predictions[t] = pred_df
                st.subheader(f"Прогноз на следующий квартал ({pred_q})")
                st.dataframe(pred_df, use_container_width=True, hide_index=True)
            else:
                st.info("Для этого тикера нет данных о будущем отчёте — прогноз пропущен.")
            st.metric(f"Текущая цена {t}", f"${price}", help=f"на {as_of}")
        except Exception as e:
            st.error(f"Не удалось проанализировать {t}: {e}")

    if results:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            for t, df in results.items():
                df.drop(columns=["eps_beat_pct"]).rename(columns=sa.COLUMN_RENAME_MAP).to_excel(
                    writer, sheet_name=t[:31], index=False)
                if t in predictions:
                    predictions[t].to_excel(writer, sheet_name=f"{t[:24]}_predict", index=False)
        st.download_button("⬇️ Скачать Excel", buf.getvalue(),
                           file_name="stock_analysis_output.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
