import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import os

# ==========================================
# 1. 初始化数据库（数据与权限均存入同一个 Excel）
# ==========================================
DB_FILE = "system_database.xlsx"

def init_system_database():
    # 如果文件存在，直接读取
    if os.path.exists(DB_FILE):
        xl = pd.ExcelFile(DB_FILE)
        df_data = pd.read_excel(xl, sheet_name="数据明细")
        df_users = pd.read_excel(xl, sheet_name="用户权限")
        return df_data, df_users
    
    # 1A. 初始化默认的【用户权限表】
    default_users = {
        "工号": ["admin", "yx001", "yj001", "ld001"],
        "密码": ["abc", "123", "123", "123"],
        "所属部门": ["管理员", "营销部", "运检部", "公司领导"],
        "角色类型": ["admin", "user", "user", "leader"]
    }
    df_users = pd.DataFrame(default_users)
    
    # 1B. 初始化默认的【预算数据表】（对照国网可控费用表结构）
    np.random.seed(42)
    depts = ["营销部", "运检部", "营销部", "运检部", "办公室", "调控中心"] * 4
    project_names = [f"2026年{d}第{i+1}批可控成本项目" for i, d in enumerate(depts)]
    
    default_data = {
        "序号": range(1, len(depts) + 1),
        "责任部门": depts,
        "项目名称": project_names,
        "项目编码": [f"WBS2026-00{i+1}" for i in range(len(depts))],
        "项目备注": ["暂无" for _ in depts],
        "预算金额": np.random.randint(5, 50, size=len(depts)).astype(float), # 万元
        "截至6月底入账金额": np.random.randint(0, 15, size=len(depts)).astype(float),
        "目前入账比例": [0.0 for _ in depts],
        "招标_是否完成": np.random.choice(["是", "否"], size=len(depts)),
        "招标_完成时间": ["2026-04-15" if x=="是" else "未完成" for x in np.random.choice(["是", "否"], size=len(depts))],
        "招标_未完成原因": ["-" for _ in depts],
        "合同签订_是否完成": np.random.choice(["是", "否"], size=len(depts)),
        "下游招采_是否完成": np.random.choice(["是", "否"], size=len(depts))
    }
    df_data = pd.DataFrame(default_data)
    df_data["目前入账比例"] = (df_data["截至6月底入账金额"] / df_data["预算金额"] * 100).round(1)
    
    # 保存为 Excel 的两个独立 Sheet
    with pd.ExcelWriter(DB_FILE, engine="openpyxl") as writer:
        df_data.to_excel(writer, sheet_name="数据明细", index=False)
        df_users.to_excel(writer, sheet_name="用户权限", index=False)
        
    return df_data, df_users

# 将数据与权限加载到 Session 缓存中
if 'df_data' not in st.session_state or 'df_users' not in st.session_state:
    df_data, df_users = init_system_database()
    st.session_state.df_data = df_data
    st.session_state.df_users = df_users

# ==========================================
# 2. 基础页面配置与登录验证
# ==========================================
st.set_page_config(page_title="国网可控费用动态管控系统", layout="wide")

if 'logged_in' not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.user_info = None

def save_to_excel():
    """便捷的数据持久化函数：随时把最新的内存数据写入本地 Excel"""
    with pd.ExcelWriter(DB_FILE, engine="openpyxl") as writer:
        st.session_state.df_data.to_excel(writer, sheet_name="数据明细", index=False)
        st.session_state.df_users.to_excel(writer, sheet_name="用户权限", index=False)

def login_page():
    st.markdown("<h2 style='text-align: center; color: #1F4E5B;'>国家电网地市公司费用预算微平台</h2>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: gray;'>数据驱动决策 • 权限安全隔离</p >", unsafe_allow_html=True)
    
    col1, col2, col3 = st.columns([1, 1.2, 1])
    with col2:
        with st.form("login_form"):
            username = st.text_input("请输入工号/账号").strip()
            password = st.text_input("请输入登录密码", type="password").strip()
            submitted = st.form_submit_button("安全登录")
            
            if submitted:
                # 从动态的 Excel 用户表中检索账号密码
                users_df = st.session_state.df_users
                user_record = users_df[users_df["工号"].astype(str) == username]
                
                if not user_record.empty and str(user_record.iloc[0]["密码"]) == password:
                    st.session_state.logged_in = True
                    st.session_state.user_info = {
                        "username": username,
                        "dept": user_record.iloc[0]["所属部门"],
                        "role": user_record.iloc[0]["角色类型"]
                    }
                    st.success("登录成功！正在加载看板...")
                    st.rerun()
                else:
                    st.error("❌ 🔒 账号或密码错误，或该工号尚未分配权限。")

# ==========================================
# 3. 系统主页
# ==========================================
def main_page():
    user = st.session_state.user_info
    df_data = st.session_state.df_data
    df_users = st.session_state.df_users
    
    # ------------------------------------------
    # 3A. 侧边栏：多功能导航面板（包含管理员专属权限管理）
    # ------------------------------------------
    with st.sidebar:
        st.markdown(f"### 👤 欢迎您，{user['username']}")
        st.markdown(f"**部门：** {user['dept']}")
        st.markdown(f"**权限：** {'系统管理员' if user['role']=='admin' else '部门填报员' if user['role']=='user' else '公司领导'}")
        st.markdown("---")
        
        # 核心功能菜单导航
        menu_options = ["📊 预算执行大屏", "🛠️ 业务明细动态维护"]
        # 如果是管理员登录，强行追加“用户权限管理”菜单
        if user["role"] == "admin":
            menu_options.append("🔑 账户与权限管理后台")
            
        page_choice = st.radio("导航菜单", menu_options)
        
        st.markdown("---")
        if st.button("安全退出系统", use_container_width=True):
            st.session_state.logged_in = False
            st.session_state.user_info = None
            st.rerun()

    # ------------------------------------------
    # 3B. 菜单一：预算执行大屏
    # ------------------------------------------
    if page_choice == "📊 预算执行大屏":
        st.markdown(f"## 📊 {user['dept']} 预算执行进度总览")
        
        # 数据流权限隔离
        if user["role"] == "user":
            filtered_df = df_data[df_data["责任部门"] == user["dept"]]
            current_view_name = user["dept"]
        else:
            # 管理员或领导可以切换查看任意部门
            depts_list = ["全公司总体"] + list(df_data["责任部门"].unique())
            selected_dept = st.selectbox("切换查看的专业部门：", depts_list)
            if selected_dept == "全公司总体":
                filtered_df = df_data
                current_view_name = "全公司"
            else:
                filtered_df = df_data[df_data["责任部门"] == selected_dept]
                current_view_name = selected_dept

        # 计算宏观数据
        total_projects = len(filtered_df)
        total_budget = filtered_df["预算金额"].sum()
        total_executed = filtered_df["截至6月底入账金额"].sum()
        exec_rate = (total_executed / total_budget * 100).round(1) if total_budget > 0 else 0.0
        
        # 指标看板行
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("项目总数量", f"{total_projects} 个")
        m2.metric("总预算金额", f"{total_budget:,.2f} 万元")
        m3.metric("已执行入账金额", f"{total_executed:,.2f} 万元")
        m4.metric("总体执行率", f"{exec_rate}%", delta=f"剩余未执行 {(total_budget-total_executed):,.1f}万元")
        
        # 图表展示
        st.markdown("#### 📈 数据趋势穿透")
        c1, c2 = st.columns(2)
        with c1:
            fig_bar = px.bar(filtered_df, x="项目名称", y=["预算金额", "截至6月底入账金额"], barmode="group", title=f"{current_view_name} 项目明细对比图")
            st.plotly_chart(fig_bar, use_container_width=True)
        with c2:
            contract_signed = len(filtered_df[filtered_df["合同签订_是否完成"] == "是"])
            fig_pie = px.pie(names=["已签合同", "未签合同"], values=[contract_signed, total_projects - contract_signed], title="合同签订状态分布", hole=0.4)
            st.plotly_chart(fig_pie, use_container_width=True)

    # ------------------------------------------
    # 3C. 菜单二：业务明细动态维护（穿透填报区）
    # ------------------------------------------
    elif page_choice == "🛠️ 业务明细动态维护":
        st.markdown("## 🛠️ 业务明细数据填报与穿透维护")
        
        if user["role"] == "user":
            # 普通部门用户只能看到并编辑本部门数据
            filtered_df = df_data[df_data["责任部门"] == user["dept"]]
            disabled_cols = [c for c in df_data.columns if c not in ["招标_是否完成", "招标_完成时间", "招标_未完成原因", "下游招采_是否完成", "项目备注"]]
            
            st.caption("🔒 系统提示：您的账户仅具有本部门权限，且仅可编辑 [招标、下游招采、备注] 字段，其余核心财务列已锁定。")
            edited_df = st.data_editor(filtered_df, disabled=disabled_cols, use_container_width=True, key="user_editor_grid")
            
            if st.button("🚀 提交并更新本部门数据", type="primary"):
                # 将编辑结果同步合并回总表
                for idx, row in edited_df.iterrows():
                    p_id = row["序号"]
                    df_data.loc[df_data["序号"] == p_id, ["招标_是否完成", "招标_完成时间", "招标_未完成原因", "下游招采_是否完成", "项目备注"]] = \
                        row[["招标_是否完成", "招标_完成时间", "招标_未完成原因", "下游招采_是否完成", "项目备注"]]
                st.session_state.df_data = df_data
                save_to_excel()
                st.success("📝 本部门填报数据已成功写入内网 Excel 数据库！")
                st.rerun()
                
        elif user["role"] == "leader":
            st.warning("🔒 领导账户处于【全局阅览模式】，不开放修改权限。")
            st.dataframe(df_data, use_container_width=True)
            
        elif user["role"] == "admin":
            st.caption("👑 管理员特权：您具有全局最高修改和删除权限，可任意编辑、增加或删除行。")
            edited_df = st.data_editor(df_data, num_rows="dynamic", use_container_width=True, key="admin_editor_grid")
            if st.button("💾 管理员强制保存全局更改", type="primary"):
                st.session_state.df_data = edited_df
                save_to_excel()
                st.success("📁 全局底层财务明细数据已完成强制重写！")
                st.rerun()

    # ------------------------------------------
    # 3D. 菜单三：管理员专属——用户权限管理后台
    # ------------------------------------------
    elif page_choice == "🔑 账户与权限管理后台" and user["role"] == "admin":
        st.markdown("## 🔑 账户与权限配置后台（管理员专属）")
        st.write("您可以在这里动态增加、修改或删除 30 多个专业部门的用户，**修改后即时生效，完全无需修改底层代码**。")
        
        # 划分为“快速添加”和“在线表格批量编辑”两个功能区
        tab1, tab2 = st.tabs(["➕ 快速添加新账号", "📝 在线编辑/删除已有账号"])
        
        with tab1:
            st.markdown("#### 快速录入新员工账号")
            with st.form("add_user_form", clear_on_submit=True):
                new_id = st.text_input("设置新工号/账号（如：yx002）").strip()
                new_pwd = st.text_input("设置初始密码", value="123").strip()
                new_dept = st.selectbox("分配所属部门", ["营销部", "运检部", "办公室", "调控中心", "财务资产部", "发展策划部", "公司领导"])
                new_role = st.selectbox("分配系统角色", ["user (普通部门填报员)", "leader (公司领导-只读)", "admin (系统管理员)"])
                
                submitted = st.form_submit_button("确认添加并同步到 Excel")
                if submitted:
                    if not new_id:
                        st.error("工号不能为空！")
                    elif new_id in df_users["工号"].astype(str).values:
                        st.error(f"❌ 工号 【{new_id}】 已存在，请勿重复添加。")
                    else:
                        # 解析角色简写
                        role_short = new_role.split(" ")[0]
                        # 插入新行
                        new_row = pd.DataFrame({"工号": [new_id], "密码": [new_pwd], "所属部门": [new_dept], "角色类型": [role_short]})
                        st.session_state.df_users = pd.concat([df_users, new_row], ignore_index=True)
                        save_to_excel()
                        st.success(f"🎉 账号【{new_id}】已成功开设，所属部门为【{new_dept}】，已实时写入 Excel 数据库！")
                        st.rerun()
                        
        with tab2:
            st.markdown("#### 全量账户矩阵（支持双击修改密码或部门，可选择整行按 Delete 键删除）")
            # 利用 data_editor 让管理员直接像操作 Excel 一样批量修改账号密码
            edited_users = st.data_editor(df_users, num_rows="dynamic", use_container_width=True, key="users_grid_editor")
            
            if st.button("💾 保存账号表格更改", type="primary"):
                st.session_state.df_users = edited_users
                save_to_excel()
                st.success("📁 账号权限配置表更新成功！新老员工可立即使用新账密登录。")
                st.rerun()

# ==========================================
# 4. 路由控制
# ==========================================
if not st.session_state.logged_in:
    login_page()
else:
    main_page()
