import streamlit as st
import sqlite3
import os
import io
from datetime import datetime
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==========================================
# 1. ESTRUTURA DO BANCO DE DADOS (SQLITE)
# ==========================================

UPLOAD_DIR = "uploads_sgpi"
if not os.path.exists(UPLOAD_DIR):
    os.makedirs(UPLOAD_DIR)

def inicializar_banco():
    """Cria e atualiza a estrutura de tabelas do banco de dados SQLite."""
    conn = sqlite3.connect("sgpi_inova_agro.db")
    cursor = conn.cursor()
    
    # 1. Tabela de Usuários
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            senha TEXT NOT NULL,
            perfil TEXT NOT NULL,
            primeiro_acesso INTEGER DEFAULT 0
        )
    ''')
    
    # Administrador Padrão
    cursor.execute("SELECT id FROM usuarios WHERE perfil = 'Admin'")
    if not cursor.fetchone():
        cursor.execute('''
            INSERT INTO usuarios (nome, email, senha, perfil, primeiro_acesso)
            VALUES ('Administrador Geral', 'admin@inovaagro.ufpel.edu.br', 'admin123', 'Admin', 1)
        ''')
    
    # 2. Tabela Principal de Projetos (Módulo 1)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS projetos_pi (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo_projeto TEXT UNIQUE NOT NULL,
            nome_projeto TEXT NOT NULL,
            empresa_parceira TEXT,
            escopo_tecnologico TEXT,
            valor_estimado_ex_ante REAL,
            data_acordo TEXT NOT NULL,
            status TEXT DEFAULT 'Em Prospecção/Acordo'
        )
    ''')
    
    # 3. Tabela de Viabilidade e Valoração Ex Post (Módulo 2)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS viabilidade_ex_post (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_id INTEGER UNIQUE NOT NULL,
            tipo_ativo TEXT NOT NULL,
            descricao_resultado TEXT NOT NULL,
            estrategia_protecao TEXT NOT NULL,
            parecer_viabilidade TEXT,
            valor_ex_post REAL,
            data_avaliacao TEXT NOT NULL,
            FOREIGN KEY (projeto_id) REFERENCES projetos_pi (id)
        )
    ''')
    
    # 4. Tabela de Contratos de Transferência (Módulo 3)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS contratos_transferencia (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_id INTEGER UNIQUE NOT NULL,
            modalidade_contrato TEXT NOT NULL,
            percentual_royalties REAL,
            valor_upfront REAL,
            vigencia_anos INTEGER,
            observacoes_contratuais TEXT,
            data_assinatura TEXT NOT NULL,
            FOREIGN KEY (projeto_id) REFERENCES projetos_pi (id)
        )
    ''')
    
    # 5. Tabela de Tramitação e Mensagens (Módulo 3)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS mensagens_projeto (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_id INTEGER NOT NULL,
            usuario_nome TEXT NOT NULL,
            usuario_perfil TEXT NOT NULL,
            texto_mensagem TEXT,
            nome_arquivo_anexo TEXT,
            data_hora TEXT NOT NULL,
            FOREIGN KEY (projeto_id) REFERENCES projetos_pi (id)
        )
    ''')

    # 6. Tabela de Manutenção e Prazos do INPI (Módulo 4)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS manutencao_inpi (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_id INTEGER NOT NULL,
            tipo_evento TEXT NOT NULL,
            data_vencimento TEXT NOT NULL,
            valor_taxa REAL,
            status_pagamento TEXT DEFAULT 'Pendente',
            observacao TEXT,
            FOREIGN KEY (projeto_id) REFERENCES projetos_pi (id)
        )
    ''')

    # 7. Tabela de Recebíveis e Royalties (Módulo 4)
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS financeiro_royalties (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            projeto_id INTEGER NOT NULL,
            tipo_recebivel TEXT NOT NULL,
            data_prevista TEXT NOT NULL,
            valor_previsto REAL NOT NULL,
            valor_recebido REAL DEFAULT 0.0,
            status_recebimento TEXT DEFAULT 'A Receber',
            FOREIGN KEY (projeto_id) REFERENCES projetos_pi (id)
        )
    ''')
    
    conn.commit()
    conn.close()

inicializar_banco()

# ==========================================
# 2. GERAÇÃO DE RELATÓRIO EXCEL (.XLSX)
# ==========================================

def gerar_excel_gerencial():
    """Gera uma planilha do Excel formatada com o histórico de todos os projetos."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Relatório Gerencial - PI"
    
    headers = [
        "Código", "Título da Tecnologia", "Empresa Parceira", "Status", 
        "Valoração Ex Ante (R$)", "Ativo Desenvolvido", "Valoração Ex Post (R$)", 
        "Contrato de Transferência", "Royalties (%)", "Upfront (R$)"
    ]
    ws.append(headers)
    
    fill_cabecalho = PatternFill(start_color="1E5028", end_color="1E5028", fill_type="solid")
    fonte_cabecalho = Font(color="FFFFFF", bold=True, size=11)
    alinhar_centro = Alignment(horizontal="center", vertical="center")
    borda_fina = Border(
        left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9')
    )
    
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = fill_cabecalho
        cell.font = fonte_cabecalho
        cell.alignment = alinhar_centro
        cell.border = borda_fina
        
    conn = sqlite3.connect("sgpi_inova_agro.db")
    cursor = conn.cursor()
    cursor.execute('''
        SELECT 
            p.codigo_projeto, p.nome_projeto, COALESCE(p.empresa_parceira, 'N/A'), p.status,
            COALESCE(p.valor_estimado_ex_ante, 0.0), COALESCE(v.tipo_ativo, 'N/A'), COALESCE(v.valor_ex_post, 0.0),
            COALESCE(c.modalidade_contrato, 'Sem Contrato'), COALESCE(c.percentual_royalties, 0.0), COALESCE(c.valor_upfront, 0.0)
        FROM projetos_pi p
        LEFT JOIN viabilidade_ex_post v ON p.id = v.projeto_id
        LEFT JOIN contratos_transferencia c ON p.id = c.projeto_id
        ORDER BY p.id DESC
    ''')
    linhas = cursor.fetchall()
    conn.close()
    
    for row_num, linha in enumerate(linhas, start=2):
        ws.append(linha)
        for col_num in range(1, len(headers) + 1):
            cell = ws.cell(row=row_num, column=col_num)
            cell.border = borda_fina
            if col_num in [1, 4, 6, 8]:
                cell.alignment = alinhar_centro

    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
        
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

# ==========================================
# 3. CONFIGURAÇÃO E IDENTIDADE VISUAL
# ==========================================

st.set_page_config(page_title="SGPI - Unidade Inova Agro UFPel", layout="wide")

# Estilização CSS com ajuste de margem para evitar corte do logotipo
st.markdown("""
    <style>
    .block-container {
        padding-top: 3rem !important;
        padding-bottom: 2rem !important;
    }
    .main-title { 
        color: #1E5028; 
        font-weight: bold; 
        margin-top: 0px;
        margin-bottom: 0px; 
    }
    .stButton>button { 
        background-color: #1E5028; 
        color: white; 
        border-radius: 5px; 
    }
    .stButton>button:hover { 
        background-color: #6EAA38; 
        color: white; 
    }
    [data-testid="stSidebar"] {
        background-color: #1E5028 !important;
    }
    [data-testid="stSidebar"] * {
        color: #FFFFFF !important;
    }
    </style>
""", unsafe_allow_html=True)

# Exibição do Cabeçalho e Logotipo
col_logo, col_titulo = st.columns([1, 3])

with col_logo:
    nome_logo = "Logo Padrão sozinha.jpg"
    if os.path.exists(nome_logo):
        try:
            img = Image.open(nome_logo)
            st.image(img, use_container_width=True)
        except Exception:
            st.warning("Erro ao carregar o logotipo.")
    else:
        st.info("💡 Salve a imagem 'Logo Padrão sozinha.jpg' na mesma pasta do script.")

with col_titulo:
    st.markdown("<h1 class='main-title'>SGPI - Gestão de Propriedade Intelectual</h1>", unsafe_allow_html=True)
    st.markdown("### Unidade Inova Agro | UFPel - Tecnologias para Agricultura")

st.markdown("---")

# ==========================================
# 4. CONTROLE DE SESSÃO E AUTENTICAÇÃO
# ==========================================

if "logado" not in st.session_state:
    st.session_state["logado"] = False
if "usuario_id" not in st.session_state:
    st.session_state["usuario_id"] = None
if "usuario_nome" not in st.session_state:
    st.session_state["usuario_nome"] = ""
if "perfil" not in st.session_state:
    st.session_state["perfil"] = None
if "trocar_senha" not in st.session_state:
    st.session_state["trocar_senha"] = False

st.sidebar.title("🔐 Acesso ao Sistema")

if not st.session_state["logado"]:
    opcao_acesso = st.sidebar.radio("Selecione uma opção:", ["Login", "Criar Conta"])
    
    if opcao_acesso == "Login":
        st.sidebar.subheader("Identificação")
        email_login = st.sidebar.text_input("E-mail:")
        senha_login = st.sidebar.text_input("Senha:", type="password")
        
        if st.sidebar.button("Entrar"):
            conn = sqlite3.connect("sgpi_inova_agro.db")
            cursor = conn.cursor()
            cursor.execute("SELECT id, nome, perfil, primeiro_acesso FROM usuarios WHERE email = ? AND senha = ?", 
                           (email_login, senha_login))
            user = cursor.fetchone()
            conn.close()
            
            if user:
                st.session_state["logado"] = True
                st.session_state["usuario_id"] = user[0]
                st.session_state["usuario_nome"] = user[1]
                st.session_state["perfil"] = user[2]
                st.session_state["trocar_senha"] = True if user[3] == 1 else False
                st.rerun()
            else:
                st.sidebar.error("E-mail ou senha incorretos.")

    elif opcao_acesso == "Criar Conta":
        st.sidebar.subheader("Novo Cadastro")
        nome_cad = st.sidebar.text_input("Nome Completo:")
        email_cad = st.sidebar.text_input("E-mail:")
        senha_cad = st.sidebar.text_input("Senha:", type="password")
        perfil_cad = st.sidebar.selectbox("Perfil de Acesso:", [
            "Responsável Técnico", "Gerente do Projeto", "Gestor de PI"
        ])
        
        if st.sidebar.button("Cadastrar Usuário"):
            if nome_cad and email_cad and senha_cad:
                try:
                    conn = sqlite3.connect("sgpi_inova_agro.db")
                    cursor = conn.cursor()
                    cursor.execute("INSERT INTO usuarios (nome, email, senha, perfil) VALUES (?, ?, ?, ?)",
                                   (nome_cad, email_cad, senha_cad, perfil_cad))
                    conn.commit()
                    conn.close()
                    st.sidebar.success("Conta criada com sucesso! Faça login.")
                except sqlite3.IntegrityError:
                    st.sidebar.error("E-mail já cadastrado.")
            else:
                st.sidebar.error("Preencha todos os campos.")

else:
    st.sidebar.write(f"Conectado como: **{st.session_state['usuario_nome']}**")
    st.sidebar.write(f"Perfil: **`{st.session_state['perfil']}`**")
    if st.sidebar.button("Sair (Logout)"):
        st.session_state["logado"] = False
        st.session_state["usuario_id"] = None
        st.session_state["usuario_nome"] = ""
        st.session_state["perfil"] = None
        st.session_state["trocar_senha"] = False
        st.rerun()

# ==========================================
# 5. ALTERAÇÃO OBRIGATÓRIA DE SENHA
# ==========================================

if st.session_state["logado"] and st.session_state["trocar_senha"]:
    st.warning("⚠️ **Primeiro Acesso Detectado:** Altere sua senha temporária para continuar.")
    with st.form(key="form_troca_senha"):
        nova_senha1 = st.text_input("Nova Senha:", type="password")
        nova_senha2 = st.text_input("Confirme a Nova Senha:", type="password")
        if st.form_submit_button("Atualizar Senha"):
            if not nova_senha1 or len(nova_senha1) < 6:
                st.error("A senha deve ter no mínimo 6 caracteres.")
            elif nova_senha1 != nova_senha2:
                st.error("As senhas não coincidem.")
            else:
                conn = sqlite3.connect("sgpi_inova_agro.db")
                cursor = conn.cursor()
                cursor.execute("UPDATE usuarios SET senha = ?, primeiro_acesso = 0 WHERE id = ?", 
                               (nova_senha1, st.session_state["usuario_id"]))
                conn.commit()
                conn.close()
                st.session_state["trocar_senha"] = False
                st.success("✅ Senha alterada com sucesso!")
                st.rerun()

# ==========================================
# 6. NAVEGAÇÃO E MÓDULOS DE OPERAÇÃO
# ==========================================

elif st.session_state["logado"]:
    
    # ------------------------------------------
    # MÓDULO DO ADMINISTRADOR
    # ------------------------------------------
    if st.session_state["perfil"] == "Admin":
        st.header("⚙️ Painel do Administrador do Sistema")
        
        aba_adm1, aba_adm2 = st.tabs(["👥 Gerenciar Usuários", "⚠️ Reinicializar Banco"])
        
        with aba_adm1:
            st.subheader("Usuários Cadastrados")
            conn = sqlite3.connect("sgpi_inova_agro.db")
            cursor = conn.cursor()
            cursor.execute("SELECT id, nome, email, perfil FROM usuarios WHERE perfil != 'Admin'")
            usrs = cursor.fetchall()
            conn.close()
            
            if not usrs:
                st.info("Nenhum usuário cadastrado.")
            else:
                dict_u = {f"{u[1]} ({u[2]}) - {u[3]}": u[0] for u in usrs}
                for u in usrs:
                    st.write(f"• **{u[1]}** ({u[2]}) — Perfil: `{u[3]}`")
                
                st.markdown("---")
                u_sel = st.selectbox("Selecione o usuário para excluir:", list(dict_u.keys()))
                if st.button("❌ Excluir Usuário"):
                    id_exc = dict_u[u_sel]
                    conn = sqlite3.connect("sgpi_inova_agro.db")
                    cursor = conn.cursor()
                    cursor.execute("DELETE FROM usuarios WHERE id = ?", (id_exc,))
                    conn.commit()
                    conn.close()
                    st.success("Usuário excluído com sucesso!")
                    st.rerun()

        with aba_adm2:
            st.subheader("Zerar Banco de Dados")
            st.error("Atenção: Esta ação apaga permanentemente todos os projetos, análises, contratos e dados financeiros.")
            confirmar = st.checkbox("Estou ciente de que os dados serão permanentemente apagados.")
            if st.button("🔴 Zerar Banco de Dados"):
                if confirmar:
                    conn = sqlite3.connect("sgpi_inova_agro.db")
                    cursor = conn.cursor()
                    cursor.execute("DELETE FROM projetos_pi")
                    cursor.execute("DELETE FROM viabilidade_ex_post")
                    cursor.execute("DELETE FROM contratos_transferencia")
                    cursor.execute("DELETE FROM mensagens_projeto")
                    cursor.execute("DELETE FROM manutencao_inpi")
                    cursor.execute("DELETE FROM financeiro_royalties")
                    conn.commit()
                    conn.close()
                    st.success("✅ Banco de dados zerado com sucesso!")
                    st.rerun()
                else:
                    st.warning("Marque a caixa de confirmação para prosseguir.")

    # ------------------------------------------
    # MÓDULOS DE OPERAÇÃO
    # ------------------------------------------
    else:
        menu = st.sidebar.radio("Selecione o Módulo de Gestão:", [
            "1. Acordo & Valoração Ex Ante",
            "2. Viabilidade & Valoração Ex Post",
            "3. Negociação & Transferência",
            "4. Manutenção INPI & Financeiro",
            "5. Relatórios Gerenciais"
        ])

        # ------------------------------------------
        # MÓDULO 1: ACORDO DE PARCERIA & EX ANTE
        # ------------------------------------------
        if menu == "1. Acordo & Valoração Ex Ante":
            st.header("📋 Módulo 1: Registro de Acordo de Parceria e Valoração Ex Ante")
            aba1, aba2 = st.tabs(["📝 Formulários do Projeto", "📊 Projetos Cadastrados"])
            
            with aba1:
                st.subheader(f"Inserção de Dados — Perfil: {st.session_state['perfil']}")
                
                conn = sqlite3.connect("sgpi_inova_agro.db")
                cursor = conn.cursor()
                cursor.execute("SELECT id, codigo_projeto, nome_projeto FROM projetos_pi")
                projs = cursor.fetchall()
                conn.close()
                
                dict_p = {f"[{p[1]}] {p[2]}": p[0] for p in projs} if projs else {}
                
                with st.expander("➕ Iniciar Novo Projeto (Código e Nome)"):
                    with st.form("form_novo_proj"):
                        c_cod = st.text_input("Código do Projeto EMBRAPII/UFPel*")
                        c_nome = st.text_input("Nome/Título do Projeto*")
                        if st.form_submit_button("Criar Projeto"):
                            if c_cod and c_nome:
                                try:
                                    conn = sqlite3.connect("sgpi_inova_agro.db")
                                    cursor = conn.cursor()
                                    dt_h = datetime.now().strftime("%Y-%m-%d")
                                    cursor.execute("INSERT INTO projetos_pi (codigo_projeto, nome_projeto, data_acordo) VALUES (?, ?, ?)",
                                                   (c_cod, c_nome, dt_h))
                                    conn.commit()
                                    conn.close()
                                    st.success("Projeto criado!")
                                    st.rerun()
                                except sqlite3.IntegrityError:
                                    st.error("Código já existente.")
                            else:
                                st.error("Preencha os campos obrigatórios.")

                if st.session_state["perfil"] in ["Responsável Técnico", "Gestor de PI"]:
                    st.markdown("---")
                    st.markdown("#### 🔬 Inserção de Dados Tecnológicos (Responsável Técnico)")
                    if dict_p:
                        sel_p_tec = st.selectbox("Selecione o Projeto para inserir escopo:", list(dict_p.keys()), key="sb_tec")
                        id_p_tec = dict_p[sel_p_tec]
                        with st.form("form_escopo_tec"):
                            escopo_txt = st.text_area("Descrição do Escopo Tecnológico que será desenvolvido:")
                            if st.form_submit_button("Salvar Escopo Tecnológico"):
                                conn = sqlite3.connect("sgpi_inova_agro.db")
                                cursor = conn.cursor()
                                cursor.execute("UPDATE projetos_pi SET escopo_tecnologico = ? WHERE id = ?", (escopo_txt, id_p_tec))
                                conn.commit()
                                conn.close()
                                st.success("Escopo tecnológico atualizado!")
                                st.rerun()

                if st.session_state["perfil"] in ["Gerente do Projeto", "Gestor de PI"]:
                    st.markdown("---")
                    st.markdown("#### 💼 Inserção de Dados Comerciais (Gerente do Projeto)")
                    if dict_p:
                        sel_p_com = st.selectbox("Selecione o Projeto para inserir dados comerciais:", list(dict_p.keys()), key="sb_com")
                        id_p_com = dict_p[sel_p_com]
                        with st.form("form_dados_comerciais"):
                            col_c1, col_c2 = st.columns(2)
                            with col_c1:
                                emp_parc = st.text_input("Empresa Parceira / Co-desenvolvedora:")
                            with col_c2:
                                val_ex = st.number_input("Valoração Estimada Ex Ante (R$):", min_value=0.0, format="%.2f")
                            if st.form_submit_button("Salvar Dados Comerciais"):
                                conn = sqlite3.connect("sgpi_inova_agro.db")
                                cursor = conn.cursor()
                                cursor.execute("UPDATE projetos_pi SET empresa_parceira = ?, valor_estimado_ex_ante = ? WHERE id = ?",
                                               (emp_parc, val_ex, id_p_com))
                                conn.commit()
                                conn.close()
                                st.success("Dados comerciais atualizados!")
                                st.rerun()

            with aba2:
                st.subheader("Projetos Registrados")
                conn = sqlite3.connect("sgpi_inova_agro.db")
                cursor = conn.cursor()
                cursor.execute("SELECT codigo_projeto, nome_projeto, empresa_parceira, valor_estimado_ex_ante, escopo_tecnologico, status FROM projetos_pi ORDER BY id DESC")
                projs_lista = cursor.fetchall()
                conn.close()
                
                if not projs_lista:
                    st.info("Nenum projeto cadastrado.")
                else:
                    for pl in projs_lista:
                        with st.expander(f"📌 [{pl[0]}] {pl[1]} — Status: `{pl[5]}`"):
                            st.write(f"**Empresa Parceira:** {pl[2] if pl[2] else 'Pendente de preenchimento'}")
                            st.write(f"**Valoração Ex Ante:** R$ {pl[3]:,.2f}" if pl[3] else "**Valoração Ex Ante:** Pendente")
                            st.write(f"**Escopo Tecnológico:** {pl[4] if pl[4] else 'Pendente de preenchimento'}")

        # ------------------------------------------
        # MÓDULO 2: VIABILIDADE & VALORAÇÃO EX POST
        # ------------------------------------------
        elif menu == "2. Viabilidade & Valoração Ex Post":
            st.header("🔬 Módulo 2: Análise de Viabilidade de Proteção & Valoração Ex Post")
            
            aba_v1, aba_v2 = st.tabs(["📝 Registrar Avaliação de Resultado", "📊 Resultados & Análises Realizadas"])
            
            conn = sqlite3.connect("sgpi_inova_agro.db")
            cursor = conn.cursor()
            cursor.execute("SELECT id, codigo_projeto, nome_projeto, valor_estimado_ex_ante FROM projetos_pi")
            projs_m2 = cursor.fetchall()
            conn.close()
            
            dict_m2 = {f"[{p[1]}] {p[2]}": (p[0], p[3]) for p in projs_m2} if projs_m2 else {}
            
            with aba_v1:
                if not dict_m2:
                    st.info("Cadastre pelo menos um projeto no Módulo 1 antes de realizar a análise do Módulo 2.")
                else:
                    st.subheader("Análise do Resultado Tecnológico Gerado")
                    sel_proj_m2 = st.selectbox("Selecione o Projeto para Análise de Resultado:", list(dict_m2.keys()))
                    id_proj_m2, val_ex_ante_ref = dict_m2[sel_proj_m2]
                    
                    st.write(f"**Valoração Ex Ante de Referência:** R$ {val_ex_ante_ref:,.2f}" if val_ex_ante_ref else "**Valoração Ex Ante:** Não cadastrada no Módulo 1")
                    
                    with st.form("form_viabilidade"):
                        col_m2_1, col_m2_2 = st.columns(2)
                        with col_m2_1:
                            tipo_ativo = st.selectbox("Tipo de Ativo Gerado*", [
                                "Patente de Invenção", "Modelo de Utilidade", "Programa de Computador (Software)",
                                "Know-How / Segredo Industrial", "Cultivar", "Desenho Industrial", "Marca"
                            ])
                            estrategia = st.selectbox("Estratégia de Proteção Recomendada*", [
                                "Depósito no INPI", "Proteção por Segredo Industrial (Know-How)",
                                "Registro de Software", "Proteção de Cultivar (SNPC)", "Publicação Aberta / Domínio Público"
                            ])
                        with col_m2_2:
                            val_ex_post = st.number_input("Valoração Ex Post Realizada (R$):", min_value=0.0, format="%.2f")
                        
                        desc_resultado = st.text_area("Descrição Detalhada do Resultado Tecnológico Desenvolvido*")
                        parecer_viab = st.text_area("Parecer do Gestor de PI (Novidade, Atividade Inventiva, Aplicação Industrial):")
                        
                        if st.form_submit_button("Salvar Análise de Viabilidade & Valoração Ex Post"):
                            if not desc_resultado:
                                st.error("A descrição do resultado é obrigatória.")
                            else:
                                dt_hoje_m2 = datetime.now().strftime("%Y-%m-%d")
                                conn = sqlite3.connect("sgpi_inova_agro.db")
                                cursor = conn.cursor()
                                cursor.execute('''
                                    INSERT INTO viabilidade_ex_post (
                                        projeto_id, tipo_ativo, descricao_resultado, estrategia_protecao,
                                        parecer_viabilidade, valor_ex_post, data_avaliacao
                                    ) VALUES (?, ?, ?, ?, ?, ?, ?)
                                    ON CONFLICT(projeto_id) DO UPDATE SET
                                        tipo_ativo=excluded.tipo_ativo,
                                        descricao_resultado=excluded.descricao_resultado,
                                        estrategia_protecao=excluded.estrategia_protecao,
                                        parecer_viabilidade=excluded.parecer_viabilidade,
                                        valor_ex_post=excluded.valor_ex_post,
                                        data_avaliacao=excluded.data_avaliacao
                                ''', (id_proj_m2, tipo_ativo, desc_resultado, estrategia, parecer_viab, val_ex_post, dt_hoje_m2))
                                
                                cursor.execute("UPDATE projetos_pi SET status = 'Análise de Viabilidade Concluída' WHERE id = ?", (id_proj_m2,))
                                conn.commit()
                                conn.close()
                                st.success("✅ Avaliação de viabilidade e valoração ex post registradas com sucesso!")
                                st.rerun()

            with aba_v2:
                st.subheader("Resultados e Valorações Ex Post Registradas")
                conn = sqlite3.connect("sgpi_inova_agro.db")
                cursor = conn.cursor()
                cursor.execute('''
                    SELECT p.codigo_projeto, p.nome_projeto, v.tipo_ativo, v.estrategia_protecao,
                           p.valor_estimado_ex_ante, v.valor_ex_post, v.parecer_viabilidade, v.data_avaliacao
                    FROM viabilidade_ex_post v
                    JOIN projetos_pi p ON v.projeto_id = p.id
                    ORDER BY v.id DESC
                ''')
                res_m2 = cursor.fetchall()
                conn.close()
                
                if not res_m2:
                    st.info("Nenhuma análise de viabilidade cadastrada até o momento.")
                else:
                    for r in res_m2:
                        with st.expander(f"🔬 [{r[0]}] {r[1]} — Ativo: `{r[2]}`"):
                            col_r1, col_r2 = st.columns(2)
                            with col_r1:
                                st.write(f"**Estratégia Adotada:** {r[3]}")
                                st.write(f"**Data da Avaliação:** {r[7]}")
                            with col_r2:
                                v_ante = f"R$ {r[4]:,.2f}" if r[4] else "N/A"
                                v_post = f"R$ {r[5]:,.2f}" if r[5] else "N/A"
                                st.write(f"**Valoração Ex Ante:** {v_ante}")
                                st.write(f"**Valoração Ex Post:** {v_post}")
                            st.write(f"**Parecer do Gestor de PI:** {r[6] if r[6] else 'Sem parecer detalhado'}")

        # ------------------------------------------
        # MÓDULO 3: NEGOCIAÇÃO & TRANSFERÊNCIA
        # ------------------------------------------
        elif menu == "3. Negociação & Transferência":
            st.header("🤝 Módulo 3: Negociação de Acordos, Transferência Tecnológica & Tramitação")
            
            aba_m3_1, aba_m3_2 = st.tabs(["📜 Instrumento Jurídico & Acordo", "💬 Tramitação & Envio de Documentos"])
            
            conn = sqlite3.connect("sgpi_inova_agro.db")
            cursor = conn.cursor()
            cursor.execute("SELECT id, codigo_projeto, nome_projeto FROM projetos_pi")
            projs_m3 = cursor.fetchall()
            conn.close()
            
            dict_m3 = {f"[{p[1]}] {p[2]}": p[0] for p in projs_m3} if projs_m3 else {}
            
            with aba_m3_1:
                if not dict_m3:
                    st.info("Nenhum projeto disponível para registro de contrato. Cadastre no Módulo 1.")
                else:
                    st.subheader("Registro do Acordo / Contrato de Transferência Tecnológica")
                    sel_p_m3 = st.selectbox("Selecione o Projeto para registrar o Acordo:", list(dict_m3.keys()))
                    id_p_m3 = dict_m3[sel_p_m3]
                    
                    with st.form("form_contrato_transferencia"):
                        col_m3_a, col_m3_b = st.columns(2)
                        with col_m3_a:
                            modalidade_contrato = st.selectbox("Modalidade do Instrumento Jurídico*", [
                                "Licenciamento Exclusivo", "Licenciamento Não-Exclusivo",
                                "Cessão Definitiva de Direitos", "Acordo de Co-desenvolvimento com Royalties",
                                "Acordo de Transferência de Tecnologia (Know-How)"
                            ])
                            royalties_pct = st.number_input("Percentual de Royalties (%):", min_value=0.0, max_value=100.0, value=5.0, step=0.5)
                        with col_m3_b:
                            upfront_val = st.number_input("Valor Inicial / Upfront (R$):", min_value=0.0, format="%.2f")
                            vigencia = st.number_input("Vigência do Contrato (Anos):", min_value=1, value=5)
                            
                        obs_contrato = st.text_area("Observações e Cláusulas Principais do Acordo:")
                        
                        if st.form_submit_button("Salvar Instrumento Jurídico"):
                            dt_assinatura = datetime.now().strftime("%Y-%m-%d")
                            conn = sqlite3.connect("sgpi_inova_agro.db")
                            cursor = conn.cursor()
                            cursor.execute('''
                                INSERT INTO contratos_transferencia (
                                    projeto_id, modalidade_contrato, percentual_royalties,
                                    valor_upfront, vigencia_anos, observacoes_contratuais, data_assinatura
                                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                                ON CONFLICT(projeto_id) DO UPDATE SET
                                    modalidade_contrato=excluded.modalidade_contrato,
                                    percentual_royalties=excluded.percentual_royalties,
                                    valor_upfront=excluded.valor_upfront,
                                    vigencia_anos=excluded.vigencia_anos,
                                    observacoes_contratuais=excluded.observacoes_contratuais,
                                    data_assinatura=excluded.data_assinatura
                            ''', (id_p_m3, modalidade_contrato, royalties_pct, upfront_val, vigencia, obs_contrato, dt_assinatura))
                            
                            cursor.execute("UPDATE projetos_pi SET status = 'Contrato de Transferência Registrado' WHERE id = ?", (id_p_m3,))
                            conn.commit()
                            conn.close()
                            st.success("✅ Instrumento Jurídico registrado com sucesso!")
                            st.rerun()

            with aba_m3_2:
                if not dict_m3:
                    st.info("Nenhum projeto disponível para tramitação.")
                else:
                    st.subheader("Painel de Tramitação e Comunicação Interativa")
                    sel_p_chat = st.selectbox("Selecione o Projeto para Acompanhar:", list(dict_m3.keys()), key="sb_chat")
                    id_p_chat = dict_m3[sel_p_chat]
                    
                    st.markdown("#### 📜 Histórico de Comunicações & Documentos")
                    conn = sqlite3.connect("sgpi_inova_agro.db")
                    cursor = conn.cursor()
                    cursor.execute('''
                        SELECT usuario_nome, usuario_perfil, texto_mensagem, nome_arquivo_anexo, data_hora 
                        FROM mensagens_projeto 
                        WHERE projeto_id = ? 
                        ORDER BY id ASC
                    ''', (id_p_chat,))
                    mensagens = cursor.fetchall()
                    conn.close()
                    
                    if not mensagens:
                        st.info("Nenhuma mensagem ou arquivo enviado para este projeto ainda.")
                    else:
                        for msg in mensagens:
                            st.markdown(f"**[{msg[4]}] {msg[0]} (`{msg[1]}`):**")
                            if msg[2]:
                                st.write(msg[2])
                            if msg[3]:
                                path_anexo = os.path.join(UPLOAD_DIR, msg[3])
                                if os.path.exists(path_anexo):
                                    with open(path_anexo, "rb") as fa:
                                        st.download_button(f"📎 Baixar Anexo ({msg[3]})", fa, file_name=msg[3], key=f"btn_dl_{msg[4]}_{msg[3]}")
                            st.markdown("---")
                    
                    st.markdown("#### ✉️ Nova Postagem / Envio de Documento")
                    with st.form(key="form_comunicacao_projeto", clear_on_submit=True):
                        txt_msg = st.text_area("Mensagem ou parecer sobre a tramitação:")
                        arq_upload = st.file_uploader("Anexar Documento (PDF, DOCX, ZIP):", type=["pdf", "docx", "zip", "png", "jpg"])
                        
                        if st.form_submit_button("Postar na Tramitação"):
                            if not txt_msg and arq_upload is None:
                                st.error("Digite uma mensagem ou anexe um arquivo para enviar.")
                            else:
                                nome_arq_salvo = None
                                if arq_upload is not None:
                                    nome_arq_salvo = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{arq_upload.name}"
                                    with open(os.path.join(UPLOAD_DIR, nome_arq_salvo), "wb") as f:
                                        f.write(arq_upload.getbuffer())
                                
                                dt_post = datetime.now().strftime("%Y-%m-%d %H:%M")
                                conn = sqlite3.connect("sgpi_inova_agro.db")
                                cursor = conn.cursor()
                                cursor.execute('''
                                    INSERT INTO mensagens_projeto (
                                        projeto_id, usuario_nome, usuario_perfil,
                                        texto_mensagem, nome_arquivo_anexo, data_hora
                                    ) VALUES (?, ?, ?, ?, ?, ?)
                                ''', (id_p_chat, st.session_state["usuario_nome"], st.session_state["perfil"], txt_msg, nome_arq_salvo, dt_post))
                                conn.commit()
                                conn.close()
                                st.success("✅ Postagem realizada com sucesso!")
                                st.rerun()

        # ------------------------------------------
        # MÓDULO 4: MANUTENÇÃO INPI & FINANCEIRO
        # ------------------------------------------
        elif menu == "4. Manutenção INPI & Financeiro":
            st.header("🏛️ Módulo 4: Acompanhamento de Manutenção junto ao INPI & Gestão Financeira")
            
            aba_m4_1, aba_m4_2 = st.tabs(["🏛️ Manutenção & Prazos INPI", "💰 Royalties & Recebíveis"])
            
            conn = sqlite3.connect("sgpi_inova_agro.db")
            cursor = conn.cursor()
            cursor.execute("SELECT id, codigo_projeto, nome_projeto FROM projetos_pi")
            projs_m4 = cursor.fetchall()
            conn.close()
            
            dict_m4 = {f"[{p[1]}] {p[2]}": p[0] for p in projs_m4} if projs_m4 else {}
            
            with aba_m4_1:
                if not dict_m4:
                    st.info("Nenhum projeto disponível para lançamento de taxas do INPI.")
                else:
                    st.subheader("Lançamento e Controle de Taxas/Anuidades")
                    sel_p_inpi = st.selectbox("Selecione o Projeto:", list(dict_m4.keys()), key="sb_inpi")
                    id_p_inpi = dict_m4[sel_p_inpi]
                    
                    with st.form("form_taxa_inpi"):
                        col_i1, col_i2 = st.columns(2)
                        with col_i1:
                            tipo_evento = st.selectbox("Tipo de Evento/Taxa*", [
                                "Anuidade (Patentes)", "Retribuição Quinquenal (Marcas)", 
                                "Taxa de Exame de Patente", "Cumprimento de Exigência", "Concessão / Expedição de Carta Patente"
                            ])
                            data_venc = st.date_input("Data de Vencimento*")
                        with col_i2:
                            val_taxa = st.number_input("Valor da Taxa (R$):", min_value=0.0, format="%.2f")
                            st_pagamento = st.selectbox("Status do Pagamento*", ["Pendente", "Pago", "Isento"])
                            
                        obs_inpi = st.text_input("Observação / Código da GRU:")
                        
                        if st.form_submit_button("Salvar Evento do INPI"):
                            conn = sqlite3.connect("sgpi_inova_agro.db")
                            cursor = conn.cursor()
                            cursor.execute('''
                                INSERT INTO manutencao_inpi (
                                    projeto_id, tipo_evento, data_vencimento, valor_taxa, status_pagamento, observacao
                                ) VALUES (?, ?, ?, ?, ?, ?)
                            ''', (id_p_inpi, tipo_evento, str(data_venc), val_taxa, st_pagamento, obs_inpi))
                            conn.commit()
                            conn.close()
                            st.success("✅ Evento do INPI registrado!")
                            st.rerun()

                    st.markdown("---")
                    st.markdown("#### 📋 Taxas e Prazos Registrados")
                    conn = sqlite3.connect("sgpi_inova_agro.db")
                    cursor = conn.cursor()
                    cursor.execute('''
                        SELECT m.tipo_evento, m.data_vencimento, m.valor_taxa, m.status_pagamento, m.observacao 
                        FROM manutencao_inpi m 
                        WHERE m.projeto_id = ? 
                        ORDER BY m.data_vencimento ASC
                    ''', (id_p_inpi,))
                    taxas = cursor.fetchall()
                    conn.close()
                    
                    if not taxas:
                        st.info("Nenhuma taxa ou anuidade registrada para este projeto.")
                    else:
                        for t in taxas:
                            st.write(f"• **Evento:** {t[0]} | **Vencimento:** `{t[1]}` | **Valor:** R$ {t[2]:,.2f} | **Status:** `{t[3]}` ({t[4]})")

            with aba_m4_2:
                if not dict_m4:
                    st.info("Nenhum projeto disponível para lançamento de royalties.")
                else:
                    st.subheader("Gestão de Recebimento de Royalties e Upfront")
                    sel_p_fin = st.selectbox("Selecione o Projeto:", list(dict_m4.keys()), key="sb_fin")
                    id_p_fin = dict_m4[sel_p_fin]
                    
                    with st.form("form_financeiro_royalties"):
                        col_f1, col_f2 = st.columns(2)
                        with col_f1:
                            tipo_receb = st.selectbox("Tipo de Lançamento*", ["Pagamento Inicial (Upfront)", "Parcela de Royalties Trimestral", "Parcela de Royalties Semestral", "Parcela de Royalties Anual"])
                            dt_prev = st.date_input("Data Prevista de Recebimento*")
                        with col_f2:
                            val_prev = st.number_input("Valor Previsto (R$)*:", min_value=0.0, format="%.2f")
                            val_rec = st.number_input("Valor Efetivamente Recebido (R$):", min_value=0.0, format="%.2f")
                            
                        st_rec = st.selectbox("Status do Recebimento*", ["A Receber", "Recebido", "Atrasado", "Cancelado"])
                        
                        if st.form_submit_button("Salvar Lançamento Financeiro"):
                            conn = sqlite3.connect("sgpi_inova_agro.db")
                            cursor = conn.cursor()
                            cursor.execute('''
                                INSERT INTO financeiro_royalties (
                                    projeto_id, tipo_recebivel, data_prevista, valor_previsto, valor_recebido, status_recebimento
                                ) VALUES (?, ?, ?, ?, ?, ?)
                            ''', (id_p_fin, tipo_receb, str(dt_prev), val_prev, val_rec, st_rec))
                            conn.commit()
                            conn.close()
                            st.success("✅ Lançamento financeiro salvo com sucesso!")
                            st.rerun()

                    st.markdown("---")
                    st.markdown("#### 💰 Histórico Financeiro do Projeto")
                    conn = sqlite3.connect("sgpi_inova_agro.db")
                    cursor = conn.cursor()
                    cursor.execute('''
                        SELECT tipo_recebivel, data_prevista, valor_previsto, valor_recebido, status_recebimento 
                        FROM financeiro_royalties 
                        WHERE projeto_id = ? 
                        ORDER BY data_prevista ASC
                    ''', (id_p_fin,))
                    lancamentos = cursor.fetchall()
                    conn.close()
                    
                    if not lancamentos:
                        st.info("Nenhum lançamento de royalties registrado para este projeto.")
                    else:
                        for l in lancamentos:
                            st.write(f"• **{l[0]}** | Data: `{l[1]}` | Previsto: R$ {l[2]:,.2f} | Recebido: R$ {l[3]:,.2f} | Status: `{l[4]}`")

        # ------------------------------------------
        # MÓDULO 5: RELATÓRIOS GERENCIAIS
        # ------------------------------------------
        elif menu == "5. Relatórios Gerenciais":
            st.header("📊 Módulo 5: Painel de Indicadores e Relatórios Gerenciais")
            
            conn = sqlite3.connect("sgpi_inova_agro.db")
            cursor = conn.cursor()
            
            cursor.execute("SELECT COUNT(*) FROM projetos_pi")
            total_proj = cursor.fetchone()[0]
            
            cursor.execute("SELECT COUNT(*) FROM contratos_transferencia")
            total_contratos = cursor.fetchone()[0]
            
            cursor.execute("SELECT SUM(valor_estimado_ex_ante) FROM projetos_pi")
            sum_ex_ante = cursor.fetchone()[0] or 0.0
            
            cursor.execute("SELECT SUM(valor_ex_post) FROM viabilidade_ex_post")
            sum_ex_post = cursor.fetchone()[0] or 0.0
            
            cursor.execute("SELECT SUM(valor_recebido) FROM financeiro_royalties WHERE status_recebimento = 'Recebido'")
            sum_royalties = cursor.fetchone()[0] or 0.0
            
            conn.close()
            
            st.markdown("### 📌 Indicadores Gerais de PI")
            col_k1, col_k2, col_k3 = st.columns(3)
            col_k1.metric("Total de Projetos", total_proj)
            col_k2.metric("Tecnologias Transferidas", total_contratos)
            col_k3.metric("Royalties Recebidos", f"R$ {sum_royalties:,.2f}")
            
            col_k4, col_k5 = st.columns(2)
            col_k4.metric("Valoração Ex Ante Acumulada", f"R$ {sum_ex_ante:,.2f}")
            col_k5.metric("Valoração Ex Post Acumulada", f"R$ {sum_ex_post:,.2f}")
            
            st.markdown("---")
            st.markdown("### 📥 Exportar Relatório Consolidado para Excel")
            st.markdown("Clique no botão abaixo para baixar a planilha formatada em `.xlsx` com o histórico de todos os projetos e contratos da Unidade Inova Agro.")
            
            excel_bytes = gerar_excel_gerencial()
            
            st.download_button(
                label="📊 Baixar Relatório Gerencial Completo (.xlsx)",
                data=excel_bytes,
                file_name=f"Relatorio_Gerencial_SGPI_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

else:
    st.info("👈 Por favor, faça login ou cadastre-se na barra lateral para acessar o sistema.")