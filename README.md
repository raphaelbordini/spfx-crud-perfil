# Webpart Cadastro de Perfil

Webpart desenvolvida em SharePoint Framework (SPFx) para gerenciar uma lista de perfis diretamente em uma página moderna do SharePoint Online.

## O que faz

Permite cadastrar, editar e excluir perfis vinculados a uma lista do SharePoint chamada **Perfil**. A tela principal exibe os registros em uma tabela com filtros por nome e nível, ordenação por coluna e paginação. O formulário abre em um modal e inclui um seletor de pessoa (PeoplePicker) para o campo Nome.

## Tecnologias

- SharePoint Framework 1.11
- React 16
- TypeScript
- Office UI Fabric React 6 (componentes visuais)
- SharePoint REST API (CRUD na lista)

## Como rodar localmente

Requer Node.js 10.x (o projeto tem `.node-version` configurado para uso com `fnm`).

```powershell
cd Perfil
fnm use
npx gulp serve --nobrowser
```

Depois abra o workbench online do seu site para testar com dados reais:

```
https://<seu-tenant>.sharepoint.com/sites/<seu-site>/_layouts/15/workbench.aspx
```

## Pré-requisitos na lista

A lista deve se chamar **Perfil** e ter as seguintes colunas:

| Nome interno | Tipo |
|---|---|
| `Nome` | Pessoa ou Grupo |
| `N_x00ed_vel` (exibição: Nível) | Escolha |
| `Validade` | Data e Hora |
| `Descri_x00e7__x00e3_o` (exibição: Descrição) | Várias linhas de texto |

## Autor

Raphael Bordini Corrêa
