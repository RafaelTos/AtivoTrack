import customtkinter as ctk
import tkinter as tk
from tkinter import messagebox, ttk
from office365.runtime.auth.user_credential import UserCredential
from office365.sharepoint.client_context import ClientContext

# --- PALETA DE CORES CUSTOMIZADA ---
COR_FUNDO = "#0A192F"
COR_FRAME = "#112240"
COR_VERDE = "#10B981"
COR_VERDE_HOVER = "#059669"
COR_AZUL = "#0284C7"
COR_AZUL_HOVER = "#0369A1"
COR_TEXTO = "#E2E8F0"

# --- CONFIGURAÇÕES DO SHAREPOINT ---
# Substitua pelos dados reais do seu ambiente
SP_URL = "https://SUA_EMPRESA.sharepoint.com/sites/SEU_SITE"
SP_USER = "seu_email@empresa.com.br"
SP_PASS = "sua_senha"
SP_LIST_NAME = "Recursos_Empresa" 

# --- FUNÇÃO DE CONEXÃO ---
def conectar_sharepoint():
    try:
        credentials = UserCredential(SP_USER, SP_PASS)
        ctx = ClientContext(SP_URL).with_credentials(credentials)
        return ctx
    except Exception as e:
        return None

# --- FUNÇÕES DE LÓGICA ---

def atualizar_tabela(filtro=""):
    # Limpa a tabela atual
    for linha in tree.get_children():
        tree.delete(linha)
    
    # Mostra cursor de carregamento
    root.config(cursor="watch")
    root.update()
    
    ctx = conectar_sharepoint()
    if not ctx:
        messagebox.showerror("Erro", "Falha ao conectar ao SharePoint. Verifique a internet e as credenciais.")
        root.config(cursor="")
        return
        
    try:
        sp_list = ctx.web.lists.get_by_title(SP_LIST_NAME)
        
        # Puxa os itens (se houver filtro, aplica na query OData)
        if filtro:
            items = sp_list.items.filter(f"substringof('{filtro}', Title) or substringof('{filtro}', Serial)").get().execute_query()
        else:
            items = sp_list.items.get().execute_query()

        for item in items:
            p = item.properties
            # 'Title' é o nome interno padrão para a primeira coluna (Nome do Ativo)
            dados = (
                p.get("Id", ""),
                p.get("Title", ""),
                p.get("Estado", ""),
                p.get("Tipo", ""),
                p.get("Setor", ""),
                p.get("Modelo", ""),
                p.get("Proprietario", ""),
                p.get("Serial", "")
            )
            tree.insert("", "end", values=dados)
            
    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao puxar dados: {e}")
    finally:
        root.config(cursor="")

def salvar_recurso():
    nome = entry_nome.get()
    estado = entry_estado.get() 
    tipo = entry_tipo.get()
    setor = entry_setor.get()   
    modelo = entry_modelo.get() 
    proprietario = entry_proprietario.get() 
    serial = entry_serial.get()

    if not all([nome, estado, tipo, setor, modelo, proprietario, serial]):
        messagebox.showwarning("Atenção", "Preencha todos os campos!")
        return

    root.config(cursor="watch")
    ctx = conectar_sharepoint()
    if ctx:
        try:
            sp_list = ctx.web.lists.get_by_title(SP_LIST_NAME)
            item_properties = {
                "Title": nome,
                "Estado": estado,
                "Tipo": tipo,
                "Setor": setor,
                "Modelo": modelo,
                "Proprietario": proprietario,
                "Serial": serial
            }
            sp_list.add_item(item_properties).execute_query()
            messagebox.showinfo("Sucesso", "Cadastrado no SharePoint!")
            limpar_campos()
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar: {e}")
        finally:
            root.config(cursor="")

def deletar_recurso():
    item_selecionado = tree.selection()
    if not item_selecionado:
        messagebox.showwarning("Atenção", "Selecione um item!")
        return
    
    if messagebox.askyesno("Confirmar", "Excluir permanentemente do SharePoint?"):
        id_recurso = tree.item(item_selecionado)['values'][0]
        ctx = conectar_sharepoint()
        if ctx:
            try:
                sp_list = ctx.web.lists.get_by_title(SP_LIST_NAME)
                sp_list.get_item_by_id(id_recurso).delete_object().execute_query()
                atualizar_tabela()
            except Exception as e:
                messagebox.showerror("Erro", str(e))

def limpar_campos():
    entry_nome.delete(0, 'end')
    entry_tipo.delete(0, 'end')
    entry_serial.delete(0, 'end')

def monitorar_abas():
    if tabview.get() == "Consulta":
        atualizar_tabela()

# --- INTERFACE ---
ctk.set_appearance_mode("dark")
root = ctk.CTk()
root.title("Gestor de Ativos SharePoint")
root.geometry("950x750")
root.configure(fg_color=COR_FUNDO)

# Configuração de Estilo da Tabela
style = ttk.Style()
style.theme_use("default")
style.configure("Treeview", background=COR_FUNDO, foreground=COR_TEXTO, rowheight=30, fieldbackground=COR_FUNDO, borderwidth=0)
style.map('Treeview', background=[('selected', COR_AZUL)])
style.configure("Treeview.Heading", background=COR_FRAME, foreground=COR_VERDE, font=('Roboto', 11, 'bold'))

tabview = ctk.CTkTabview(root, command=monitorar_abas, fg_color=COR_FRAME, 
                         segmented_button_selected_color=COR_AZUL, 
                         segmented_button_selected_hover_color=COR_AZUL_HOVER)
tabview.pack(pady=10, padx=10, fill="both", expand=True)

aba_cadastro = tabview.add("Cadastro")
aba_consulta = tabview.add("Consulta")

# --- ABA CADASTRO (Simplificada para o exemplo) ---
ctk.CTkLabel(aba_cadastro, text="Novo Ativo", font=("Roboto", 20, "bold"), text_color=COR_VERDE).pack(pady=10)
entry_nome = ctk.CTkEntry(aba_cadastro, placeholder_text="Nome", width=300, border_color=COR_AZUL)
entry_nome.pack(pady=5)
# ... adicione os outros campos (estado, tipo, etc) conforme o código anterior ...
entry_estado = ctk.CTkOptionMenu(aba_cadastro, values=["ativo", "estoque", "manutenção", "baixa"], fg_color=COR_AZUL)
entry_estado.pack(pady=5)
entry_tipo = ctk.CTkEntry(aba_cadastro, placeholder_text="Tipo", width=300)
entry_tipo.pack(pady=5)
entry_setor = ctk.CTkOptionMenu(aba_cadastro, values=["TI", "Operacional"], fg_color=COR_AZUL)
entry_setor.pack(pady=5)
entry_modelo = ctk.CTkEntry(aba_cadastro, placeholder_text="Modelo", width=300)
entry_modelo.pack(pady=5)
entry_proprietario = ctk.CTkEntry(aba_cadastro, placeholder_text="Proprietário", width=300)
entry_proprietario.pack(pady=5)
entry_serial = ctk.CTkEntry(aba_cadastro, placeholder_text="Serial", width=300)
entry_serial.pack(pady=5)

ctk.CTkButton(aba_cadastro, text="Salvar no SharePoint", fg_color=COR_VERDE, hover_color=COR_VERDE_HOVER, command=salvar_recurso).pack(pady=20)

# --- ABA CONSULTA ---
frame_topo = ctk.CTkFrame(aba_consulta, fg_color="transparent")
frame_topo.pack(pady=10, fill="x")

entry_busca = ctk.CTkEntry(frame_topo, placeholder_text="Pesquisar por nome ou serial...", width=350)
entry_busca.pack(side="left", padx=10)

ctk.CTkButton(frame_topo, text="Buscar", width=100, fg_color=COR_VERDE, command=lambda: atualizar_tabela(entry_busca.get())).pack(side="left")
ctk.CTkButton(frame_topo, text="🔄 Atualizar", width=100, fg_color="transparent", border_width=1, border_color=COR_AZUL, command=atualizar_tabela).pack(side="right", padx=10)

colunas = ("id", "nome", "estado", "tipo", "setor", "modelo", "proprietario", "serial")
tree = ttk.Treeview(aba_consulta, columns=colunas, show="headings")
for col in colunas:
    tree.heading(col, text=col.upper())
    tree.column(col, width=100)

tree.pack(pady=10, padx=10, fill="both", expand=True)

ctk.CTkButton(aba_consulta, text="🗑️ Excluir Selecionado", fg_color="#BE123C", command=deletar_recurso).pack(pady=10)

# --- COMANDO PARA CARREGAR DADOS AO INICIAR ---
# Isso garante que a tabela não comece vazia
root.after(100, atualizar_tabela) 

root.mainloop()