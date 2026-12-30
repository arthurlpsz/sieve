"""Interface Web Local — Gestão, Exportação, Comparação e Dashboard de Biblioteca Musical."""

from pathlib import Path
import pandas as pd
import plotly.express as px
import streamlit as st

from src.dashboard_analytics import (
    build_comparison_excel_bytes,
    compare_libraries,
    compute_excel_dashboard_stats,
    compute_spotify_dashboard_stats,
    load_excel_library,
)
from src.migrator import run_migration
from src.exporter import (
    dataframe_to_csv_bytes,
    dataframe_to_excel_bytes,
    export_liked_tracks,
    export_playlist_tracks,
    list_user_playlists,
)
from src.spotify_client import (
    DEFAULT_REDIRECT_URI,
    TOKEN_CACHE,
    clear_oauth_token,
    complete_auth_from_url,
    get_authorize_url,
    get_spotify_client,
    get_stored_credentials,
    has_saved_credentials,
    has_valid_token,
    save_credentials,
)

st.set_page_config(
    page_title="sieve",
    page_icon="assets/sieve-icon.png",
    layout="wide",
    initial_sidebar_state="expanded",
)

css_path = Path("assets/style.css")
if css_path.exists():
    st.markdown(f"<style>{css_path.read_text(encoding='utf-8')}</style>", unsafe_allow_html=True)

DEFAULT_XLSX = Path("Musicas_Curtidas.xlsx")

if "exported_df" not in st.session_state:
    st.session_state["exported_df"] = None
if "exported_label" not in st.session_state:
    st.session_state["exported_label"] = ""
if "user_playlists" not in st.session_state:
    st.session_state["user_playlists"] = None


def style_chart(fig, title: str, height: int = 330, show_legend: bool = True):
    """Padroniza o visual dos gráficos Plotly para máxima legibilidade no tema escuro."""
    fig.update_layout(
        template="plotly_dark",
        height=height,
        title=dict(text=title, font=dict(size=15, color="#F8FAFC"), x=0, xanchor="left"),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Poppins, sans-serif", size=12, color="#CBD5E1"),
        margin=dict(t=46, b=24, l=36, r=16),
        showlegend=show_legend,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.01,
            xanchor="right",
            x=1.0,
            title_text="",
            font=dict(size=11, color="#CBD5E1"),
        ),
        hoverlabel=dict(bgcolor="#1E293B", bordercolor="#334155", font_size=12),
    )
    fig.update_xaxes(showgrid=False, title_font=dict(size=11, color="#94A3B8"))
    fig.update_yaxes(gridcolor="rgba(255,255,255,0.06)", title_font=dict(size=11, color="#94A3B8"))
    return fig


def render_spotify_auth_box(key_prefix: str = "default"):
    """Login OAuth direto na interface em 2 passos."""
    st.info("Conecte sua conta do Spotify em 2 passos para liberar a exportação automática:")
    try:
        auth_url = get_authorize_url()
        st.markdown(f"**Passo 1:** [Clique aqui para autorizar no Spotify]({auth_url})")
    except Exception as exc:
        st.error(f"Erro ao gerar link de login: {exc}")
        return

    with st.form(f"oauth_paste_form_{key_prefix}"):
        callback_url = st.text_input(
            "Passo 2: Cole a URL completa que abriu no navegador (com ?code=...)",
            placeholder="http://127.0.0.1:8888/callback?code=...",
        )
        ok = st.form_submit_button("Concluir Conexão", type="primary")
        if ok:
            try:
                complete_auth_from_url(callback_url)
                st.success("Conectado com sucesso.")
                st.rerun()
            except Exception as exc:
                st.error(f"Não foi possível concluir o login: {exc}")


# ==============================================================================
# SIDEBAR
# ==============================================================================
with st.sidebar:
    st.image("assets/sieve-logo.svg", width=132)
    st.caption("Processamento local • sem envio a terceiros")

    if has_valid_token():
        st.markdown(
            '<div class="sieve-status-pill"><span class="sieve-dot sieve-dot-ok"></span>Spotify conectado</div>',
            unsafe_allow_html=True,
        )
    elif has_saved_credentials():
        st.markdown(
            '<div class="sieve-status-pill"><span class="sieve-dot sieve-dot-warn"></span>Login pendente</div>',
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            '<div class="sieve-status-pill"><span class="sieve-dot sieve-dot-off"></span>Sem credenciais</div>',
            unsafe_allow_html=True,
        )

    st.divider()
    st.subheader("Fontes de Dados")

    uploaded_xlsx = st.file_uploader(
        "Planilha Excel (.xlsx)",
        type=["xlsx"],
        help="Se não enviar, carrega automaticamente o Musicas_Curtidas.xlsx da pasta.",
    )
    xlsx_source = uploaded_xlsx if uploaded_xlsx is not None else (DEFAULT_XLSX if DEFAULT_XLSX.exists() else None)

    if uploaded_xlsx is not None:
        st.caption(f"Ativa: `{uploaded_xlsx.name}`")
    elif DEFAULT_XLSX.exists():
        st.caption("Ativa: `Musicas_Curtidas.xlsx` (pasta local)")
    else:
        st.caption("Nenhuma planilha carregada")

    with st.expander("Importar CSV manual", expanded=False):
        uploaded_csv = st.file_uploader(
            "Arquivo CSV do Spotify",
            type=["csv"],
            help="Opcional: substitui a exportação feita pela aba Exportar do Spotify.",
        )
        if uploaded_csv is not None:
            st.session_state["exported_df"] = pd.read_csv(uploaded_csv)
            st.session_state["exported_label"] = uploaded_csv.name

    if st.session_state.get("exported_df") is not None:
        lbl = st.session_state.get("exported_label") or "Spotify"
        cnt = len(st.session_state["exported_df"])
        st.caption(f"Spotify em memória: `{lbl}` ({cnt} faixas)")

excel_rows = []
excel_df = pd.DataFrame()
if xlsx_source is not None:
    try:
        excel_rows, excel_df = load_excel_library(xlsx_source)
    except Exception as exc:
        st.sidebar.error(f"Erro ao ler Excel: {exc}")

spotify_df = st.session_state.get("exported_df")

# ==============================================================================
# ABAS PRINCIPAIS
# ==============================================================================
OPCOES_MENU = {
    "Dashboard": ":material/bar_chart: Dashboard",
    "Exportar do Spotify": ":material/download: Exportar do Spotify",
    "Comparar Biblioteca": ":material/compare_arrows: Comparar Biblioteca",
    "Migrar para o Spotify": ":material/cloud_upload: Migrar para o Spotify",
    "Credenciais e Cache": ":material/settings: Credenciais e Cache",
}

aba_ativa = st.segmented_control(
    "Navegação",
    options=list(OPCOES_MENU.keys()),
    format_func=lambda key: OPCOES_MENU[key],
    default="Dashboard",
    label_visibility="collapsed",
    width="stretch",
)

# Garante que nunca fique None se o usuário clicar na aba já ativa
if not aba_ativa:
    aba_ativa = "Dashboard"


# ------------------------------------------------------------------------------
# ABA 1: DASHBOARD DA BIBLIOTECA
# ------------------------------------------------------------------------------
def _render_excel_dashboard(df_ex: pd.DataFrame, source_name: str):
    st.markdown(f'<div class="sieve-source-tag">Fonte ativa: <strong>{source_name}</strong></div>', unsafe_allow_html=True)
    stats_ex = compute_excel_dashboard_stats(df_ex)

    st.markdown('<div class="sieve-kpi-row">', unsafe_allow_html=True)
    k1, k2, k3, k4, k5 = st.columns(5)
    with k1:
        with st.container(border=True):
            st.metric("Registros", f"{stats_ex['total_registros']:,}".replace(",", "."), help="Total de linhas na planilha")
    with k2:
        with st.container(border=True):
            st.metric("Faixas (QTD)", f"{stats_ex['total_qtd']:,}".replace(",", "."))
    with k3:
        with st.container(border=True):
            st.metric("Singles", f"{stats_ex['singles']:,}".replace(",", "."), delta_color="off")
    with k4:
        with st.container(border=True):
            st.metric("Álbuns / EPs", f"{stats_ex['colecoes']:,}".replace(",", "."), delta_color="off")
    with k5:
        with st.container(border=True):
            st.metric("Artistas Únicos", f"{stats_ex['artistas_unicos']:,}".replace(",", "."))
    st.markdown("</div>", unsafe_allow_html=True)

    col_a, col_b = st.columns([1.15, 1.0])
    with col_a:
        with st.container(border=True):
            df_aba = stats_ex["por_aba"].rename(columns={"Colecoes": "Álbuns / EPs"})
            fig_aba = px.bar(
                df_aba,
                x="Período (Aba)",
                y=["Singles", "Álbuns / EPs"],
                barmode="group",
                text_auto=True,
                labels={"value": "Registros", "variable": ""},
                color_discrete_sequence=["#38BDF8", "#818CF8"],
            )
            fig_aba.update_traces(textposition="outside", textfont_size=11)
            fig_aba.update_xaxes(title_text=None)
            st.plotly_chart(style_chart(fig_aba, "Registros por Período", height=325), width="stretch")

    with col_b:
        with st.container(border=True):
            df_tipo = stats_ex["por_tipo"].copy()
            total_pie = max(df_tipo["Registros"].sum(), 1)
            df_tipo["LabelLegenda"] = df_tipo.apply(
                lambda r: f"{r['Tipo']} ({r['Registros'] / total_pie * 100:.1f}%)",
                axis=1,
            )
            fig_tipo = px.pie(
                df_tipo,
                names="LabelLegenda",
                values="Registros",
                hole=0.62,
                color_discrete_sequence=["#38BDF8", "#818CF8", "#22D3EE", "#64748B"],
            )
            fig_tipo.update_traces(
                textinfo="none",
                hovertemplate="<b>%{label}</b><br>%{value} registros<extra></extra>",
            )
            fig_tipo = style_chart(fig_tipo, "Distribuição por Tipo", height=325)
            fig_tipo.update_layout(
                legend=dict(
                    orientation="v",
                    yanchor="middle",
                    y=0.5,
                    xanchor="left",
                    x=1.02,
                    font=dict(size=12, color="#E2E8F0"),
                ),
                margin=dict(t=46, b=16, l=16, r=120),
                annotations=[
                    dict(
                        text=f"<b>{stats_ex['total_registros']:,}</b><br><span style='font-size:11px;color:#94A3B8'>registros</span>".replace(",", "."),
                        x=0.5,
                        y=0.5,
                        font=dict(size=20, color="#F8FAFC"),
                        showarrow=False,
                    )
                ],
            )
            st.plotly_chart(fig_tipo, width="stretch")

    col_c, col_d = st.columns(2)
    with col_c:
        if not stats_ex["por_ano"].empty:
            with st.container(border=True):
                fig_ano = px.area(
                    stats_ex["por_ano"],
                    x="Ano",
                    y="Registros",
                    color_discrete_sequence=["#38BDF8"],
                )
                fig_ano.update_traces(
                    line=dict(width=2.2),
                    fillcolor="rgba(56, 189, 248, 0.16)",
                )
                fig_ano.update_xaxes(title_text=None)
                st.plotly_chart(style_chart(fig_ano, "Evolução por Ano de Estreia", height=320, show_legend=False), width="stretch")

    with col_d:
        if not stats_ex["top_artistas"].empty:
            with st.container(border=True):
                fig_art = px.bar(
                    stats_ex["top_artistas"].sort_values("Registros"),
                    x="Registros",
                    y="Artista",
                    orientation="h",
                    text_auto=True,
                    color_discrete_sequence=["#38BDF8"],
                )
                fig_art.update_traces(textposition="outside", textfont_size=11)
                fig_art.update_yaxes(title_text=None)
                st.plotly_chart(style_chart(fig_art, "Top 15 Artistas na Planilha", height=320, show_legend=False), width="stretch")


def _render_spotify_dashboard(df_sp: pd.DataFrame, source_label: str):
    st.markdown(f'<div class="sieve-source-tag">Fonte ativa: <strong>{source_label}</strong></div>', unsafe_allow_html=True)
    stats_sp = compute_spotify_dashboard_stats(df_sp)

    st.markdown('<div class="sieve-kpi-row">', unsafe_allow_html=True)
    s1, s2, s3, s4, s5 = st.columns(5)
    with s1:
        with st.container(border=True):
            st.metric("Faixas", f"{stats_sp['total_faixas']:,}".replace(",", "."))
    with s2:
        with st.container(border=True):
            st.metric("Álbuns Únicos", f"{stats_sp['albuns_unicos']:,}".replace(",", "."))
    with s3:
        with st.container(border=True):
            st.metric("Artistas Únicos", f"{stats_sp['artistas_unicos']:,}".replace(",", "."))
    with s4:
        with st.container(border=True):
            st.metric("Duração Total", f"{stats_sp['duracao_horas']} h")
    with s5:
        with st.container(border=True):
            st.metric("Explicit", f"{stats_sp['explicit_pct']}%")
    st.markdown("</div>", unsafe_allow_html=True)

    if stats_sp["undefined_cnt"] > 0:
        st.warning(f"Detectados {stats_sp['undefined_cnt']} registro(s) `undefined` (arquivos locais ou faixas indisponíveis).")

    sc1, sc2 = st.columns(2)
    with sc1:
        if not stats_sp["top_artistas"].empty:
            with st.container(border=True):
                fig_sp_art = px.bar(
                    stats_sp["top_artistas"].sort_values("Faixas"),
                    x="Faixas",
                    y="Artista",
                    orientation="h",
                    text_auto=True,
                    color_discrete_sequence=["#38BDF8"],
                )
                fig_sp_art.update_traces(textposition="outside", textfont_size=11)
                fig_sp_art.update_yaxes(title_text=None)
                st.plotly_chart(style_chart(fig_sp_art, "Top 15 Artistas no Spotify", height=340, show_legend=False), width="stretch")
    with sc2:
        if not stats_sp["por_ano"].empty:
            with st.container(border=True):
                fig_sp_yr = px.bar(
                    stats_sp["por_ano"],
                    x="Ano",
                    y="Faixas",
                    color_discrete_sequence=["#818CF8"],
                )
                fig_sp_yr.update_xaxes(title_text=None)
                st.plotly_chart(style_chart(fig_sp_yr, "Faixas por Ano de Lançamento", height=340, show_legend=False), width="stretch")


if aba_ativa == "Dashboard":
    has_ex = not excel_df.empty
    has_sp = spotify_df is not None and not spotify_df.empty

    if not has_ex and not has_sp:
        st.subheader("Visão Geral da Biblioteca")
        st.info("Carregue `Musicas_Curtidas.xlsx` na barra lateral ou exporte uma playlist na aba **Exportar do Spotify**.")
    elif has_ex and has_sp:
        h_col, sel_col = st.columns([2.2, 1.3])
        with h_col:
            st.subheader("Visão Geral da Biblioteca")
        with sel_col:
            visao = st.radio(
                "Visualizar:",
                ["Planilha Excel", "Spotify"],
                horizontal=True,
                label_visibility="collapsed",
            )
        if visao == "Planilha Excel":
            ex_name = uploaded_xlsx.name if uploaded_xlsx is not None else "Musicas_Curtidas.xlsx"
            _render_excel_dashboard(excel_df, ex_name)
        else:
            _render_spotify_dashboard(spotify_df, st.session_state.get("exported_label") or "Exportação Atual")
    elif has_ex:
        st.subheader("Visão Geral da Biblioteca")
        ex_name = uploaded_xlsx.name if uploaded_xlsx is not None else "Musicas_Curtidas.xlsx"
        _render_excel_dashboard(excel_df, ex_name)
    else:
        st.subheader("Visão Geral da Biblioteca")
        _render_spotify_dashboard(spotify_df, st.session_state.get("exported_label") or "Exportação Atual")


# ------------------------------------------------------------------------------
# ABA 2: EXPORTAÇÃO PRÓPRIA DO SPOTIFY
# ------------------------------------------------------------------------------
elif aba_ativa == "Exportar do Spotify":
    st.header("Exportação Direta do Spotify")
    st.write(
        "Exporte todas as suas Músicas Curtidas ou qualquer Playlist pela Spotify Web API, "
        "sem limite de 1.000 faixas e sem compartilhar dados com terceiros."
    )

    if not has_saved_credentials():
        st.warning("Configure primeiro seu `Client ID` e `Client Secret` na aba **Credenciais e Cache**.")
    elif not has_valid_token():
        render_spotify_auth_box("export")
    else:
        # Carrega automaticamente as playlists na primeira abertura da aba autenticada
        if st.session_state["user_playlists"] is None:
            try:
                with st.spinner("Buscando suas playlists no Spotify..."):
                    sp_client = get_spotify_client(interactive=False, open_browser=False)
                    st.session_state["user_playlists"] = list_user_playlists(sp_client)
            except Exception as exc:
                st.error(f"Erro ao carregar playlists automaticamente: {exc}")

        modo = st.radio(
            "Fonte para exportação:",
            ["Playlist da minha conta", "Músicas Curtidas (Saved Tracks)", "Playlist por Link / ID"],
            horizontal=True,
        )

        selected_playlist_id = None
        selected_playlist_name = "Musicas_Curtidas_Spotify"

        if modo == "Playlist da minha conta":
            pls = st.session_state.get("user_playlists") or []
            col_sel, col_ref = st.columns([5, 1], vertical_alignment="bottom")
            with col_ref:
                if st.button("Atualizar lista", icon=":material/refresh:", use_container_width=True):
                    try:
                        sp_client = get_spotify_client(interactive=False, open_browser=False)
                        st.session_state["user_playlists"] = list_user_playlists(sp_client)
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Erro ao atualizar: {exc}")

            if pls:
                options = {f"{p['name']} ({p['tracks_total']} faixas)": p for p in pls}
                with col_sel:
                    choice = st.selectbox("Selecione a playlist:", list(options.keys()))
                chosen = options[choice]
                selected_playlist_id = chosen["id"]
                selected_playlist_name = chosen["name"]

                vis = "Pública" if chosen["public"] else "Privada"
                ext_url = chosen.get("external_url", "")
                link_html = f' • <a href="{ext_url}" target="_blank" class="sieve-link">Abrir no Spotify ↗</a>' if ext_url else ""

                with st.container(border=True):
                    img_col, info_col = st.columns([1, 6], vertical_alignment="center")
                    with img_col:
                        if chosen.get("image_url"):
                            st.image(chosen["image_url"], width=104)
                        else:
                            st.caption("Sem capa")
                    with info_col:
                        st.markdown(f'<div class="sieve-pl-title">{chosen["name"]}</div>', unsafe_allow_html=True)
                        st.markdown(
                            f'<div class="sieve-pl-meta">'
                            f'<strong>{chosen["tracks_total"]}</strong> faixas &nbsp;•&nbsp; '
                            f'Criador: <strong>{chosen["owner"] or "Você"}</strong> &nbsp;•&nbsp; '
                            f'{vis}{link_html}'
                            f'</div>',
                            unsafe_allow_html=True,
                        )

        elif modo == "Playlist por Link / ID":
            pl_input = st.text_input("Cole o link ou ID da playlist do Spotify:")
            if pl_input:
                selected_playlist_id = pl_input
                selected_playlist_name = "Playlist_Spotify"

        if st.button("Iniciar Exportação Completa", type="primary", icon=":material/play_arrow:"):
            try:
                sp_client = get_spotify_client(interactive=False, open_browser=False)
                prog = st.progress(0, text="Conectando ao Spotify...")

                def on_progress(done, total):
                    pct = min(done / max(total, 1), 1.0)
                    prog.progress(pct, text=f"Exportando... {done} de {total} faixas")

                if modo == "Músicas Curtidas (Saved Tracks)":
                    df_out = export_liked_tracks(sp_client, progress_callback=on_progress)
                    label = "Músicas Curtidas (Spotify)"
                else:
                    if not selected_playlist_id:
                        st.error("Selecione ou informe uma playlist antes de exportar.")
                        st.stop()
                    df_out = export_playlist_tracks(sp_client, selected_playlist_id, progress_callback=on_progress)
                    label = selected_playlist_name

                prog.progress(1.0, text=f"Concluído: {len(df_out)} faixas exportadas.")
                st.session_state["exported_df"] = df_out
                st.session_state["exported_label"] = label
                st.session_state["export_just_done"] = len(df_out)
                st.rerun()
            except Exception as exc:
                st.error(f"Erro durante a exportação: {exc}")

    exported_count = st.session_state.pop("export_just_done", None)
    if exported_count is not None:
        st.success(f"{exported_count} faixas exportadas com sucesso.")

    spotify_df = st.session_state.get("exported_df")
    if spotify_df is not None and not spotify_df.empty:
        st.divider()
        st.subheader(f"Prévia: {st.session_state['exported_label']} ({len(spotify_df)} faixas)")
        st.dataframe(spotify_df.head(100), width="stretch")

        dl1, dl2 = st.columns(2)
        with dl1:
            st.download_button(
                "Baixar CSV (.csv)",
                data=dataframe_to_csv_bytes(spotify_df),
                file_name="Playlist.csv",
                mime="text/csv",
                icon=":material/download:",
                use_container_width=True,
            )
        with dl2:
            st.download_button(
                "Baixar Excel (.xlsx)",
                data=dataframe_to_excel_bytes(spotify_df),
                file_name="Spotify_Export.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                icon=":material/download:",
                use_container_width=True,
            )

# ------------------------------------------------------------------------------
# ABA 3: COMPARAÇÃO INTEGRADA
# ------------------------------------------------------------------------------
elif aba_ativa == "Comparar Biblioteca":
    st.header("Comparar planilha e Spotify")

    if excel_df.empty or spotify_df is None or spotify_df.empty:
        st.info("Carregue `Musicas_Curtidas.xlsx` e uma exportação/CSV do Spotify para comparar.")
    else:
        comp = st.session_state.get("comp_result")

        btn_col1, btn_col2 = st.columns([1.4, 1.0])
        with btn_col1:
            if st.button(
                "Executar Comparação Completa (Ordenada por Artista)",
                type="primary",
                icon=":material/compare_arrows:",
                use_container_width=True,
            ):
                with st.spinner("Cruzando faixas, álbuns, versões e duplicidades..."):
                    st.session_state["comp_result"] = compare_libraries(excel_rows, spotify_df)
                    st.rerun()

        if comp:
            with btn_col2:
                xlsx_bytes = build_comparison_excel_bytes(comp, len(spotify_df), len(excel_rows))
                st.download_button(
                    "Baixar Relatório Completo (.xlsx com 6 abas)",
                    data=xlsx_bytes,
                    file_name="Comparacao_Spotify_Musicas_Curtidas_Por_Artista.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    icon=":material/download:",
                    use_container_width=True,
                )

            st.markdown('<div class="sieve-kpi-row">', unsafe_allow_html=True)
            m1, m2, m3, m4, m5 = st.columns(5)
            with m1:
                with st.container(border=True):
                    st.metric("Cobertas no Excel", f"{comp['cobertas_spotify']:,}".replace(",", "."))
            with m2:
                with st.container(border=True):
                    st.metric("Faltando no Excel", f"{len(comp['faltando_excel']):,}".replace(",", "."))
            with m3:
                with st.container(border=True):
                    st.metric("Faltando no Spotify", f"{len(comp['faltando_spotify']):,}".replace(",", "."))
            with m4:
                with st.container(border=True):
                    st.metric("Duplicadas", f"{len(comp['duplicadas']):,}".replace(",", "."))
            with m5:
                with st.container(border=True):
                    st.metric("Divergências", f"{len(comp['divergencias']):,}".replace(",", "."))
            st.markdown("</div>", unsafe_allow_html=True)

            sub_opcoes = {
                "faltando_excel": f"Faltando no Excel ({len(comp['faltando_excel'])})",
                "faltando_spotify": f"Faltando no Spotify ({len(comp['faltando_spotify'])})",
                "duplicadas": f"Duplicadas ({len(comp['duplicadas'])})",
                "divergencias": f"Divergências ({len(comp['divergencias'])})",
                "conferencia_albuns": f"Conferência de Álbuns ({len(comp['conferencia_albuns'])})",
            }

            sub_ativa = st.segmented_control(
                "Filtro da tabela",
                options=list(sub_opcoes.keys()),
                format_func=lambda k: sub_opcoes[k],
                default="faltando_excel",
                label_visibility="collapsed",
                width="stretch",
            )
            if not sub_ativa:
                sub_ativa = "faltando_excel"

            st.dataframe(comp[sub_ativa], width="stretch")

# ------------------------------------------------------------------------------
# ABA 4: MIGRAR PARA O SPOTIFY
# ------------------------------------------------------------------------------
elif aba_ativa == "Migrar para o Spotify":
    st.header("Migrar Musicas_Curtidas.xlsx para o Spotify")
    st.write(
        "Busca e adiciona as faixas e álbuns da sua planilha às **Músicas Curtidas** do Spotify, "
        "salvando o andamento em `progress.json`."
    )
    if excel_df.empty:
        st.info("Carregue `Musicas_Curtidas.xlsx` para habilitar a migração.")
    elif not has_saved_credentials():
        st.warning("Configure suas credenciais na aba **Credenciais e Cache** antes de migrar.")
    elif not has_valid_token():
        render_spotify_auth_box("migrate")
    else:
        escopo_opcoes = ["Planilha inteira (Musicas_Curtidas.xlsx)"]
        df_faltando_sp = pd.DataFrame()
        if spotify_df is not None and not spotify_df.empty:
            comp_mig = compare_libraries(excel_rows, spotify_df)
            df_faltando_sp = comp_mig["faltando_spotify"]
            if not df_faltando_sp.empty:
                escopo_opcoes.insert(0, f"Apenas o que falta no Spotify ({len(df_faltando_sp)} registros)")

        escopo = st.radio("O que você deseja enviar:", escopo_opcoes, horizontal=True)

        c_opt1, c_opt2, c_opt3 = st.columns(3)
        with c_opt1:
            use_progress = st.checkbox("Pular itens já salvos em progress.json", value=True)
        with c_opt2:
            dry_run = st.checkbox("Modo simulação (apenas testar buscas)", value=False)
        with c_opt3:
            clear_first = st.checkbox("Apagar curtidas atuais antes", value=False)

        if clear_first and not dry_run:
            st.warning("Atenção: todas as suas Músicas Curtidas atuais no Spotify serão removidas antes de iniciar.")

        df_mig_base = excel_df.rename(
            columns={
                "tipo": "TIPO",
                "nome_raw": "NOME",
                "artista_raw": "ARTISTAS/GRUPO",
                "disco": "DISCO",
                "estreia": "ESTREIA",
                "sheet": "__aba",
            }
        ).copy()

        if escopo.startswith("Apenas o que falta"):
            chaves_faltando = set(
                zip(
                    df_faltando_sp["NOME (Excel)"].astype(str).str.strip(),
                    df_faltando_sp["ARTISTAS/GRUPO (Excel)"].astype(str).str.strip(),
                )
            )
            df_target = df_mig_base[
                df_mig_base.apply(
                    lambda r: (str(r.get("NOME", "")).strip(), str(r.get("ARTISTAS/GRUPO", "")).strip()) in chaves_faltando,
                    axis=1,
                )
            ].copy()
        else:
            df_target = df_mig_base

        st.caption(f"Registros selecionados para processamento: **{len(df_target)}**")

        if st.button("Iniciar Migração para o Spotify", type="primary", icon=":material/cloud_upload:"):
            if df_target.empty:
                st.info("Nenhum registro pendente para enviar.")
            else:
                prog_bar = st.progress(0, text="Preparando migração...")

                def on_mig_progress(done: int, total: int, label: str):
                    pct = min(done / max(total, 1), 1.0)
                    prog_bar.progress(pct, text=f"Processando {done} de {total}: {label}")

                res_mig = run_migration(
                    df_target,
                    use_progress=use_progress,
                    dry_run=dry_run,
                    clear_library_first=clear_first,
                    progress_callback=on_mig_progress,
                )
                st.session_state["migration_result"] = res_mig

        res_mig = st.session_state.get("migration_result")
        if res_mig:
            st.divider()
            prefixo = "[Simulação] " if res_mig["dry_run"] else ""
            st.subheader(f"{prefixo}Resumo da Migração")
            st.markdown('<div class="sieve-kpi-row">', unsafe_allow_html=True)
            m1, m2, m3, m4 = st.columns(4)
            with m1:
                with st.container(border=True):
                    st.metric("Singles Adicionados", res_mig["added_tracks"])
            with m2:
                with st.container(border=True):
                    st.metric("Álbuns Adicionados", res_mig["added_albums"])
            with m3:
                with st.container(border=True):
                    st.metric("Pulados (progress.json)", res_mig["skipped"])
            with m4:
                with st.container(border=True):
                    st.metric("Não Encontrados", len(res_mig["not_found"]))
            st.markdown("</div>", unsafe_allow_html=True)

            if not res_mig["not_found"].empty:
                with st.expander(f"Ver itens não encontrados ({len(res_mig['not_found'])})"):
                    st.dataframe(res_mig["not_found"], width="stretch")

            if not res_mig["errors"].empty:
                with st.expander(f"Ver erros durante o envio ({len(res_mig['errors'])})"):
                    st.dataframe(res_mig["errors"], width="stretch")

# ------------------------------------------------------------------------------
# ABA 5: CREDENCIAIS & CACHE
# ------------------------------------------------------------------------------
elif aba_ativa == "Credenciais e Cache":
    st.header("Credenciais do Spotify e Cache Local")
    cid_cur, csec_cur, ruri_cur = get_stored_credentials()

    with st.form("creds_form"):
        cid_in = st.text_input("Spotify Client ID", value=cid_cur or "")
        csec_in = st.text_input("Spotify Client Secret", value=csec_cur or "", type="password")
        ruri_in = st.text_input("Redirect URI", value=ruri_cur or DEFAULT_REDIRECT_URI)
        submitted = st.form_submit_button("Salvar no Keyring Local", type="primary")
        if submitted:
            try:
                save_credentials(cid_in, csec_in, ruri_in)
                st.success("Credenciais salvas com segurança.")
                st.rerun()
            except Exception as exc:
                st.error(f"Erro ao salvar: {exc}")

    st.divider()
    st.subheader("Token OAuth e Cache")
    st.caption(f"Local do token atual: `{TOKEN_CACHE}`")
    c_tok, c_a, c_b = st.columns(3)
    with c_tok:
        if st.button("Resetar Token OAuth", use_container_width=True):
            if clear_oauth_token():
                st.session_state["user_playlists"] = None
                st.success("Token OAuth removido.")
                st.rerun()
            else:
                st.info("Nenhum token OAuth salvo encontrado.")
    with c_a:
        if st.button("Limpar spotify_cache.json", use_container_width=True):
            p = Path("spotify_cache.json")
            if p.exists():
                p.unlink()
                st.success("spotify_cache.json removido.")
            else:
                st.info("spotify_cache.json não encontrado.")
    with c_b:
        if st.button("Limpar progress.json", use_container_width=True):
            p = Path("progress.json")
            if p.exists():
                p.unlink()
                st.success("progress.json removido.")
            else:
                st.info("progress.json não encontrado.")
