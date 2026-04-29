# Sistema de Login para Excel com VBA

## Instruções de Instalação

### 1. Preparar o Excel
1. Abra o Microsoft Excel
2. Pressione `ALT + F11` para abrir o Editor VBA
3. No menu `Inserir`, importe os formulários:
   - Clique com botão direito no projeto → `Importar Arquivo...`
   - Importe `frmLogin.frm`
   - Importe `frmAdmin.frm`

### 2. Adicionar o Código do Módulo
1. No Editor VBA, clique em `Inserir` → `Módulo`
2. Cole todo o conteúdo do arquivo `Module.bas`

### 3. Configurar o ThisWorkbook
1. No Project Explorer, dê duplo clique em `ThisWorkbook`
2. Cole o conteúdo do arquivo `ThisWorkbook.cls`

### 4. Criar o Usuário Administrador
1. Execute a macro `CreateAdminUser`:
   - Pressione `ALT + F8`
   - Selecione `CreateAdminUser`
   - Clique em `Executar`

### 5. Salvar o Arquivo
1. Salve como **Pasta de Trabalho Habilitada para Macro do Excel (.xlsm)**
2. Feche e reabra o arquivo para testar

## Credenciais Padrão
- **Username:** admin
- **Password:** admin123

## Estrutura do Sistema

### Planilha "Users" (Muito Oculta)
| Coluna | Campo      |
|--------|------------|
| A      | Username   |
| B      | Password   |
| C      | Role       |
| D      | Status     |
| F      | Último Login|

### Formulários
- **frmLogin**: Tela de autenticação com 3 tentativas máximas
- **frmAdmin**: Painel para gerenciar usuários (CRUD)

### Recursos de Segurança
- Planilhas protegidas com senha
- Planilha de usuários como `xlSheetVeryHidden`
- Bloqueio após 3 tentativas falhas
- Controle de status (Ativo/Inativo)
- Último login registrado

## Uso

### Para fazer login:
1. Abra a planilha
2. O formulário de login aparecerá automaticamente
3. Insira seu username e password
4. Clique em "Entrar" ou pressione Enter

### Para gerenciar usuários (Admin):
1. Faça login como administrador
2. Execute a macro `OpenAdminPanel` ou use o atalho configurado

## Personalização

### Alterar senha de proteção das planilhas:
No arquivo `Module.bas`, substitua `"Admin@123"` pela nova senha.

### Alterar número máximo de tentativas:
No `frmLogin`, altere `MaxAttempts` na linha 8.
