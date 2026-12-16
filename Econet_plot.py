import io
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

st.set_page_config(layout="wide", page_title="Econet DataScope Analyzer")
st.title("Econet Pro Data Analyzer")


@st.cache_data(show_spinner="Reading and indexing CSV data...")
def load_data(file_bytes: bytes) -> pd.DataFrame:
    df = pd.read_csv(io.BytesIO(file_bytes))
    if "Date" in df.columns and "Time" in df.columns:
        try:
            dt_strings = df["Date"].astype(str) + " " + df["Time"].astype(str)
            df["Datetime"] = pd.to_datetime(dt_strings, cache=True)
        except Exception:
            df["Datetime"] = df.index
    else:
        df["Datetime"] = df.index
    return df


# ---------------------------------------------------------
# 1. UPLOAD DATA
# ---------------------------------------------------------
uploaded_file = st.file_uploader("Upload your CSV file here", type=["csv"])

if uploaded_file is not None:
    df = load_data(uploaded_file.getvalue())
    st.success(f"Loaded {len(df):,} rows successfully!")

    numeric_columns = df.select_dtypes(include="number").columns.tolist()

    st.divider()

    # ---------------------------------------------------------
    # 2. DASHBOARD BUILDER (Rows, Columns, Speed, and Axes)
    # ---------------------------------------------------------
    st.markdown("### Dashboard Builder")

    col1, col2, col3, col4 = st.columns([1, 1, 1, 1])
    with col1:
        grid_rows = st.number_input("Number of Rows", min_value=1, max_value=10, value=1)
    with col2:
        grid_cols = st.number_input("Number of Columns", min_value=1, max_value=10, value=1)
    with col3:
        show_markers = st.checkbox("Show point markers", value=False, help="Keep unchecked for fastest plotting")
    with col4:
        fast_downsample = st.checkbox(
            "Fast downsample (15k pts max)",
            value=len(df) > 50000,
            help="Speeds up huge CSVs by plotting evenly spaced points",
        )

    if fast_downsample and len(df) > 15000:
        step = max(1, len(df) // 15000)
        plot_df = df.iloc[::step]
    else:
        plot_df = df

    total_graphs = grid_rows * grid_cols
    all_graphs_config = []

    st.markdown(f"**Configure your {total_graphs} graph(s) below:**")
    tabs = st.tabs([f"Graph {i+1}" for i in range(total_graphs)])

    for i, tab in enumerate(tabs):
        with tab:
            st.subheader(f"Graph {i+1} Setup")
            num_axes = st.number_input(
                f"How many Y-Axes for Graph {i+1}?",
                min_value=1,
                max_value=10,
                value=1,
                key=f"axes_{i}",
            )

            graph_vars = []
            axis_cols = st.columns(num_axes)
            for a in range(num_axes):
                with axis_cols[a]:
                    selected = st.multiselect(
                        f"Axis {a+1} Variables",
                        options=numeric_columns,
                        key=f"g{i}_a{a}",
                    )
                    graph_vars.append(selected)

            all_graphs_config.append(graph_vars)

    st.divider()

    # ---------------------------------------------------------
    # 3. DRAW THE SYNCHRONIZED CUSTOM GRID & GRAPHS
    # ---------------------------------------------------------
    st.markdown("### Your Custom Dashboard *(Zoom any graph to sync all — double-click to reset)*")

    # Check if at least one graph has variables selected
    active_graphs = [
        [vars_list for vars_list in cfg if len(vars_list) > 0]
        for cfg in all_graphs_config
    ]
    has_any_data = any(len(g) > 0 for g in active_graphs)

    if not has_any_data:
        st.info("Select variables in the tabs above to generate your synchronized dashboard.")
    else:
        h_space = min(0.14, 0.5 / grid_cols) if grid_cols > 1 else 0.05
        v_space = min(0.10, 0.5 / grid_rows) if grid_rows > 1 else 0.08

        fig = make_subplots(
            rows=grid_rows,
            cols=grid_cols,
            shared_xaxes="all",
            subplot_titles=[f"Graph {i+1}" for i in range(total_graphs)],
            horizontal_spacing=h_space,
            vertical_spacing=v_space,
        )

        trace_mode = "lines+markers" if show_markers else "lines"
        next_extra_y = total_graphs + 1
        first_active_idx = None

        for idx in range(1, total_graphs + 1):
            active_axes = active_graphs[idx - 1]
            if len(active_axes) == 0:
                continue

            if first_active_idx is None:
                first_active_idx = idx

            x_axis_name = "x" if idx == 1 else f"x{idx}"
            x_layout_key = "xaxis" if idx == 1 else f"xaxis{idx}"
            y_axis_name = "y" if idx == 1 else f"y{idx}"
            y_layout_key = "yaxis" if idx == 1 else f"yaxis{idx}"

            # Shrink this subplot's right edge if it has > 2 Y-axes
            d0, d1 = fig.layout[x_layout_key].domain
            subplot_width = d1 - d0
            extra_axes = max(0, len(active_axes) - 2)
            shift = min(0.055, (subplot_width * 0.45) / extra_axes) if extra_axes > 0 else 0.0
            domain_end = d1 - (extra_axes * shift)
            fig.layout[x_layout_key].domain = [d0, domain_end]

            for axis_index, vars_in_axis in enumerate(active_axes):
                if axis_index == 0:
                    target_y = y_axis_name
                    fig.layout[y_layout_key].update(title="Axis 1", side="left")
                else:
                    target_y = f"y{next_extra_y}"
                    target_y_layout = f"yaxis{next_extra_y}"
                    next_extra_y += 1

                    if axis_index == 1:
                        fig.layout[target_y_layout] = dict(
                            title="Axis 2",
                            side="right",
                            overlaying=y_axis_name,
                            anchor=x_axis_name,
                        )
                    else:
                        pos = min(1.0, domain_end + shift * (axis_index - 1))
                        fig.layout[target_y_layout] = dict(
                            title=f"Axis {axis_index+1}",
                            side="right",
                            overlaying=y_axis_name,
                            anchor="free",
                            position=pos,
                        )

                for var in vars_in_axis:
                    fig.add_trace(
                        go.Scattergl(
                            x=plot_df["Datetime"],
                            y=plot_df[var],
                            name=f"G{idx}: {var}" if total_graphs > 1 else var,
                            mode=trace_mode,
                            connectgaps=False,
                            xaxis=x_axis_name,
                            yaxis=target_y,
                        )
                    )

        # Link every subplot's X-axis zoom to the first active subplot
        anchor_x = "x" if first_active_idx == 1 else f"x{first_active_idx}"
        for k in range(1, total_graphs + 1):
            xk = "xaxis" if k == 1 else f"xaxis{k}"
            if k != first_active_idx:
                fig.layout[xk].matches = anchor_x
            fig.layout[xk].showticklabels = True

        fig.update_layout(
            height=max(480, 380 * grid_rows),
            hovermode="x unified",
            uirevision=uploaded_file.name,
            margin=dict(t=80, b=40),
            legend=dict(orientation="h", yanchor="bottom", y=1.03, xanchor="left", x=0),
        )

        st.plotly_chart(fig)