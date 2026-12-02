import hashlib
import pandas as pd
import streamlit as st

# ==========================================
# 页面基础设置
# ==========================================
st.set_page_config(page_title="Tesco 标贴与纸箱生成系统", page_icon="📦", layout="wide")

for k, v in {"batch": None, "auth_ok": False}.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ==========================================
# 访问控制（可选口令门；未在 Secrets 配置则不拦截）
# ==========================================
def check_password():
    try:
        expected = st.secrets.get("app_password", None)
    except Exception:
        expected = None
    if not expected or st.session_state.get("auth_ok"):
        return
    st.title("🔒 Tesco 标贴系统 · 内部访问")
    pwd = st.text_input("请输入访问口令", type="password")
    if pwd:
        if pwd == expected:
            st.session_state.auth_ok = True
            st.rerun()
        else:
            st.error("口令错误，请重试。")
    st.stop()


check_password()


from engine import build_blank_template, load_cdu_df_bundled, run_all, preview_pdf
from cdu_store import cloud_configured, load_settings, save_settings
from rules import CDU_COLS, enrich_row, requested_kinds, safe_str, is_yes, is_neg, ALL_TYPES, TYPE_LABELS, TAPE_LOOKUP, cdu_df_to_map, preflight, build_plan, input_fingerprint

# UI（v2：网页粘贴原始数据 + 公式后台化 + CDU 按 ITF 自动匹配）
# ==========================================
from rules import INPUT_COLUMNS, TYPE_INPUT_GUIDES, input_columns_for, apply_input_edits
FESTIVALS = [x[0] for x in TAPE_LOOKUP]


def _empty_input_df(n=15):
    return pd.DataFrame("", index=range(n), columns=INPUT_COLUMNS)


def _clean_input_df(df):
    df = df.fillna("").astype(str)
    df.columns = [str(c).strip() for c in df.columns]
    if df.columns.duplicated().any():
        raise ValueError("存在重复表头，请按模板整理列名")
    key = [c for c in ["产品品名", "产品英文名", "PO号", "ITF"] if c in df.columns]
    if key:
        mask = df[key].apply(lambda r: any(str(v).strip() for v in r), axis=1)
        df = df[mask]
    return df.reset_index(drop=True)



def _save_input_edits():
    if "input_df" not in st.session_state:
        return
    revision = st.session_state.get("input_revision", 0)
    changes = st.session_state.get(f"input_editor_{revision}", {})
    st.session_state.input_df = apply_input_edits(st.session_state.input_df, changes)
    st.session_state.input_revision = revision + 1


st.title("📦 Tesco 标贴与纸箱生成系统")
st.caption("Made By Sherry ｜ 仅供 Suncha 内部使用 ｜ v5 · 先选款式，再填数据")

st.markdown("**第一步：选择本次要制作的款式**")
st.caption("可多选；下方说明和表格会显示所选款式需要的字段。")
cols = st.columns(4)
selected = [t for i, t in enumerate(ALL_TYPES)
            if cols[i].checkbox(TYPE_LABELS[t], value=False, key=f"chk_{t}", on_change=_save_input_edits)]
visible_columns = input_columns_for(selected)
if selected:
    st.markdown("**填写说明**")
    for kind in selected:
        st.markdown(f"- **{TYPE_LABELS[kind]}**：{TYPE_INPUT_GUIDES[kind]}")
    st.caption("号码按文本填写并保留前导 0；数量为正整数，重量和尺寸大于 0，净重不能超过毛重。行级开关留空按规则自动，Y=生成，N=不生成。")

# Load on every rerun so another session's saved products are visible.
try:
    cdu_map = cdu_df_to_map(load_cdu_df_bundled())
    cdu_map.update(load_settings())
except Exception as exc:
    st.error(f"读取已保存 CDU 设置失败：{exc}。请恢复设置后重试。")
    st.stop()
with st.sidebar:
    st.header("🏷️ 已记忆的 CDU 设置")
    st.caption("直接在表格填写或粘贴：ITF 为 14 位号码；Y=直接接触 CDU，N=不接触，留空=待确认。填完点击保存，其他人下次打开也能自动带出。")
    remembered = pd.DataFrame([(k, *v) for k, v in sorted(cdu_map.items())], columns=CDU_COLS)
    # Stable editor input preserves unsaved changes across Streamlit reruns.
    if "cdu_table_base" not in st.session_state:
        st.session_state.cdu_table_base = remembered.copy()
        st.session_state.cdu_table_snapshot = dict(cdu_map)
    if st.session_state.pop("cdu_table_saved", False):
        st.success("CDU 设置已保存。")
    cdu_edited = st.data_editor(st.session_state.cdu_table_base, num_rows="dynamic",
        height=260, width="stretch", hide_index=True, key="cdu_table_editor",
        column_config={
            "ITF": st.column_config.TextColumn("ITF", help="按文本填写 14 位数字，保留开头的 0"),
            "外箱接触CDU": st.column_config.SelectboxColumn("外箱接触CDU", options=["", "Y", "N"]),
            "内盒接触CDU": st.column_config.SelectboxColumn("内盒接触CDU", options=["", "Y", "N"]),
        })
    cdu_pending = False
    cdu_table_error = None
    cdu_changes = {}
    try:
        for _, item in cdu_edited.iterrows():
            if not safe_str(item.get("ITF")) and any(safe_str(item.get(c)) for c in CDU_COLS[1:]):
                raise ValueError("已选择 CDU 的行必须填写 ITF 号码")
        edited_map = cdu_df_to_map(cdu_edited)
        if set(st.session_state.cdu_table_snapshot) - set(edited_map):
            raise ValueError("已保存的 ITF 请保留；无需 CDU 时将对应项改为 N。")
        cdu_changes = {k: v for k, v in edited_map.items() if st.session_state.cdu_table_snapshot.get(k) != v}
        cdu_pending = bool(cdu_changes)
    except ValueError as exc:
        cdu_table_error = str(exc)
        cdu_pending = True
        st.error(cdu_table_error)
    if cdu_pending:
        st.info("表格修改尚未保存，请先保存再生成标签。")
    if st.button("保存 CDU 表格", disabled=not cdu_pending or cdu_table_error is not None):
        try:
            changes = pd.DataFrame([(k, *v) for k, v in cdu_changes.items()], columns=CDU_COLS)
            save_settings(changes)
        except Exception as exc:
            st.error(f"保存失败：{exc}")
        else:
            for key in ("cdu_table_base", "cdu_table_snapshot", "cdu_table_editor"):
                st.session_state.pop(key, None)
            st.session_state.cdu_table_saved = True
            st.rerun()
    if st.button("重新载入已保存设置", help="放弃表格中尚未保存的修改，并读取最新设置"):
        for key in ("cdu_table_base", "cdu_table_snapshot", "cdu_table_editor"):
            st.session_state.pop(key, None)
        st.rerun()
    st.download_button("⬇️ 备份 CDU 清单", remembered.to_csv(index=False).encode("utf-8-sig"),
                       "cdu_list.csv", "text/csv", width="stretch")
    if cloud_configured():
        st.success("CDU 云数据库已连接")
        st.caption(f"已记忆 {len(cdu_map)} 个 ITF，设置独立于网站部署保存。")
    else:
        st.warning("当前使用本地存储。在 Streamlit Cloud 上，请配置云数据库后再保存长期设置。")
        st.caption(f"已记忆 {len(cdu_map)} 个 ITF；云端重建可能丢失，请导出备份。")
    st.divider()
    st.download_button("⬇️ 下载所选款式 Excel 模板", data=build_blank_template(selected),
                       disabled=not selected,
                       file_name="Tesco数据源模板.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       width="stretch")

if not selected:
    st.session_state.batch = None
    st.info("请先选择至少一种款式，选好后显示填写说明和数据表格。")
    st.stop()

st.markdown("**第二步：填写数据**（公式、命名、条码由系统自动计算）")
mode = st.radio("录入方式", ["① 粘贴 / 编辑数据（推荐）", "② 上传 Excel"], horizontal=True, label_visibility="collapsed")

df = None
if mode.startswith("①"):
    st.caption(f"当前显示 {len(visible_columns)} 列。请按当前表头顺序粘贴；完整旧表请用 Excel 上传。切换款式会保留已填数据，隐藏列不会被清空。")
    if "input_df" not in st.session_state:
        st.session_state.input_df = _empty_input_df()
    yn = ["", "Y", "N"]
    colcfg = {c: st.column_config.SelectboxColumn(c, options=yn, width="small")
              for c in ["是否要做外箱", "是否要做内盒", "是否需要ITF-UK", "是否需要ITF-CE", "是否要做BD"]}
    colcfg["节日logo"] = st.column_config.SelectboxColumn("节日logo", options=[""] + FESTIVALS)
    for column in INPUT_COLUMNS:
        if column not in st.session_state.input_df:
            st.session_state.input_df[column] = ""
    colcfg.update({c: None for c in st.session_state.input_df.columns if c not in visible_columns})
    revision = st.session_state.get("input_revision", 0)
    edited = st.data_editor(st.session_state.input_df, num_rows="dynamic",
                            width="stretch", key=f"input_editor_{revision}", column_config=colcfg,
                            column_order=visible_columns, on_change=_save_input_edits)
    df = _clean_input_df(edited)
    if len(df):
        st.success(f"当前有效数据 {len(df)} 行。")
else:
    uploaded = st.file_uploader("上传数据源 Excel（原始数据即可，无需公式）", type=["xlsx"])
    if uploaded is not None:
        try:
            df = _clean_input_df(pd.read_excel(uploaded, dtype=str))
            st.success(f"读取成功，共 {len(df)} 行。派生字段已按原始数据重新计算。")
            st.dataframe(df.reindex(columns=visible_columns, fill_value=""), hide_index=True, width="stretch")
        except Exception as exc:
            st.error(f"读取失败，请使用下载的 .xlsx 模板：{exc}")
            df = None

# ---- 第三步：自动体检 + 生成 ----
if df is not None and len(df):
    st.markdown("**第三步：检查并生成**")

    # Keep confirmation next to production, for pasted rows and Excel uploads alike.
    confirmation_rows = []
    for idx, raw in df.iterrows():
        row = enrich_row(raw, cdu_map)
        if "inner" not in requested_kinds(row, selected):
            continue
        flag = row.get("内盒是否直接接触CDU")
        choice = "是" if is_yes(flag) else "否" if is_neg(flag) else "待确认"
        source = "本次填写" if safe_str(raw.get("内盒是否直接接触CDU")) else "已记忆" if choice != "待确认" else "待确认"
        confirmation_rows.append({"数据行": idx, "产品品名": safe_str(row.get("产品品名")),
                                  "ITF": safe_str(row.get("ITF")), "来源": source,
                                  "内盒是否直接接触CDU": choice})
    if confirmation_rows:
        st.markdown("**内盒 CDU 确认**")
        st.caption("请选择内盒是否直接接触 CDU：是＝加印 CDU 文案，否＝不加印。已记忆产品自动带出；可直接修改。保存后下次自动匹配。")
        confirmation_key = "confirm_cdu_" + input_fingerprint(df, selected, {})[:16]
        confirmations = st.data_editor(pd.DataFrame(confirmation_rows), hide_index=True,
            width="stretch", key=confirmation_key,
            disabled=["数据行", "产品品名", "ITF", "来源"],
            column_config={"数据行": None, "内盒是否直接接触CDU": st.column_config.SelectboxColumn(
                "内盒是否直接接触 CDU", options=["待确认", "是", "否"], required=True)})
        updates = []
        for _, item in confirmations.iterrows():
            flag = {"是": "Y", "否": "N"}.get(item["内盒是否直接接触CDU"], "待确认")
            df.loc[int(item["数据行"]), "内盒是否直接接触CDU"] = flag
            key = safe_str(item["ITF"])
            updates.append([key, cdu_map.get(key, ("", ""))[0], flag])
        pending = sum(item[2] == "待确认" for item in updates)
        if pending:
            st.warning(f"还有 {pending} 行内盒 CDU 未确认，确认前不能生成。")
        if st.button("保存本批次 CDU 设置，下次自动匹配", disabled=bool(pending) or cdu_pending):
            try:
                if any(not item[0] for item in updates):
                    raise ValueError("请先补全 ITF 号码")
                save_settings(pd.DataFrame(updates, columns=CDU_COLS), inner_only=True)
                st.success("CDU 设置已保存，下次输入相同 ITF 将自动带出。")
            except Exception as exc:
                st.error(f"CDU 设置未保存：{exc}")

    # 按所选类型体检（只勾选 ITF 时，只校验 ITF 所需字段，其余数据不必填/不报错）
    issues = preflight(df, selected, cdu_map) if selected else []
    if not selected:
        st.info("请在上方勾选要生成的类型。")
    elif issues:
        from collections import OrderedDict
        grouped = OrderedDict()
        for it in issues:
            grouped.setdefault(it["PO号"], []).append(it)
        st.error(f"⚠️ 数据体检发现 {len(issues)} 处问题，涉及 {len(grouped)} 个 PO（按 PO 对照上方表格修改）：")
        gp_rows = [{"PO号": po, "问题数": len(its),
                    "问题": "；".join((f"{i['列']}：{i['问题']}" if i["列"] else i["问题"]) for i in its)}
                   for po, its in grouped.items()]
        st.dataframe(pd.DataFrame(gp_rows), width="stretch", hide_index=True)
    elif not cdu_pending:
        st.success("✅ 数据体检通过，未发现问题。")

    plan = build_plan(df, selected, cdu_map) if selected else []
    unique_plan = [p for p in plan if p["duplicate_of"] is None]
    counts = {t: sum(p["type"] == t for p in unique_plan) for t in selected}
    st.caption("预计输出：" + " · ".join(f"{t} {n} 份" for t, n in counts.items()) + f"；相同内容 {len(plan) - len(unique_plan)} 项将在成功后合并。")
    with st.expander("生成前核对任务清单", expanded=False):
        if plan:
            st.dataframe(pd.DataFrame([{
                "行": p['source_row'], "类型": p['kind'], "文件名": p['name'],
                "处理": f"与第 {p['duplicate_of']} 行相同，成功后合并" if p['duplicate_of'] else "生成",
            } for p in plan]), hide_index=True, width="stretch")
        else:
            st.info("当前没有待生成项，请检查开关。")
    st.caption("修改数据、生成类型或 CDU 清单后，旧批次将失效；请重新生成。")
    if st.button("🚀 开始生成", type="primary", width="stretch",
                 disabled=bool(issues) or not plan or cdu_pending):
        st.session_state.batch = None
        progress = st.progress(0.0)
        try:
            st.session_state.batch = run_all(df, selected, cdu_map, on_progress=progress.progress)
        except Exception as exc:
            st.error(f"生成未完成：{exc}")
        finally:
            progress.empty()

fingerprint = input_fingerprint(df, selected, cdu_map)
batch = st.session_state.batch
if batch and (batch['fingerprint'] != fingerprint or cdu_pending):
    st.session_state.batch = None
    batch = None
    st.info("数据或选项已变化，旧结果已失效，请重新生成。")
if batch:
    manifest = batch['manifest']
    st.divider()
    summary = f"生成 {manifest['pdf_count']} 个 PDF · 失败 {manifest['failed']} 项 · 合并 {manifest['skipped']} 项"
    if manifest['failed']: st.warning("本批次部分失败：" + summary)
    elif manifest['pdf_count']: st.success(summary)
    else: st.warning("没有生成任何 PDF。")
    st.caption(f"生成时间：{manifest['generated_at']} · 数据 {manifest['input_rows']} 行 · 批次 {batch['fingerprint'][:10]}")
    st.dataframe(pd.DataFrame(batch['results']), hide_index=True, width="stretch")
    if batch['pdfs']:
        choice = st.selectbox("预览标签（按类型 / 文件名）", sorted(batch['pdfs']))
        st.image(preview_pdf(batch['pdfs'][choice]), width=600)
        st.download_button("📥 下载本批次结果 (.zip)", data=batch['zip_data'],
                           file_name=batch['name'], mime="application/zip", type="primary")
        st.caption("ZIP 包含成功的 PDF、生成明细和批次信息。失败项不会包含在 PDF 中。")
