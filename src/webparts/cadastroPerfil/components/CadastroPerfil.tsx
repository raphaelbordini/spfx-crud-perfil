import * as React from 'react';
import styles from './CadastroPerfil.module.scss';
import { ICadastroPerfilProps } from './ICadastroPerfilProps';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { PrimaryButton, DefaultButton, IconButton } from 'office-ui-fabric-react/lib/Button';
import { TextField } from 'office-ui-fabric-react/lib/TextField';
import { Dropdown, IDropdownOption } from 'office-ui-fabric-react/lib/Dropdown';
import { Spinner, SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
import { MessageBar, MessageBarType } from 'office-ui-fabric-react/lib/MessageBar';
import { NormalPeoplePicker } from 'office-ui-fabric-react/lib/Pickers';
import { IPersonaProps } from 'office-ui-fabric-react/lib/Persona';
import { Modal } from 'office-ui-fabric-react/lib/Modal';
import { Dialog, DialogType, DialogFooter } from 'office-ui-fabric-react/lib/Dialog';

// Estende IPersonaProps para guardar o ID numérico do usuário no SharePoint
interface IPersonaUsuario extends IPersonaProps {
  spId?: number;
}

interface IPerfilItem {
  ID: number;
  Nome: { Id: number; Title: string };
  N_x00ed_vel: string;
  Validade: string;
  Descri_x00e7__x00e3_o: string;
}

interface INotificacao {
  mensagem: string;
  tipo: 'success' | 'error' | 'info';
}

interface IEstado {
  itens: IPerfilItem[];
  carregando: boolean;
  filtroNome: string;
  filtroNivel: string;
  colunaOrdem: string;
  direcaoOrdem: 'asc' | 'desc';
  paginaAtual: number;
  itensPorPagina: number;
  mostrarFormulario: boolean;
  itemAtual: IPerfilItem | null;
  formNivel: string;
  formValidade: string;
  formDescricao: string;
  formPessoa: IPersonaUsuario[];
  erroFormulario: string;
  salvando: boolean;
  itemParaExcluir: IPerfilItem | null;
  notificacao: INotificacao | null;
}

const NOME_LISTA = 'Perfil';

const NIVEIS: IDropdownOption[] = [
  { key: 'Iniciante', text: 'Iniciante' },
  { key: 'Intermediário', text: 'Intermediário' },
  { key: 'Avançado', text: 'Avançado' }
];

const opcoesNivel: IDropdownOption[] = [{ key: '', text: 'Selecione...' }, ...NIVEIS];
const opcoesNivelFiltro: IDropdownOption[] = [{ key: '', text: 'Todos os Níveis' }, ...NIVEIS];

export default class CadastroPerfil extends React.Component<ICadastroPerfilProps, IEstado> {
  private timerNotificacao: ReturnType<typeof setTimeout> | null = null;

  constructor(props: ICadastroPerfilProps) {
    super(props);
    this.state = {
      itens: [],
      carregando: true,
      filtroNome: '',
      filtroNivel: '',
      colunaOrdem: '',
      direcaoOrdem: 'asc',
      paginaAtual: 1,
      itensPorPagina: 10,
      mostrarFormulario: false,
      itemAtual: null,
      formNivel: '',
      formValidade: '',
      formDescricao: '',
      formPessoa: [],
      erroFormulario: '',
      salvando: false,
      itemParaExcluir: null,
      notificacao: null
    };
  }

  public componentDidMount(): void {
    this.carregarItens();
  }

  public componentWillUnmount(): void {
    if (this.timerNotificacao) clearTimeout(this.timerNotificacao);
  }

  private get urlLista(): string {
    return `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${NOME_LISTA}')`;
  }

  private exibirNotificacao = (mensagem: string, tipo: INotificacao['tipo']): void => {
    if (this.timerNotificacao) clearTimeout(this.timerNotificacao);
    this.setState({ notificacao: { mensagem, tipo } });
    this.timerNotificacao = setTimeout(() => this.setState({ notificacao: null }), 4000);
  }

  private carregarItens = (): void => {
    this.setState({ carregando: true });
    const url = `${this.urlLista}/items?$select=ID,Nome/Id,Nome/Title,N_x00ed_vel,Validade,Descri_x00e7__x00e3_o&$expand=Nome&$orderby=ID desc`;

    this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((resp: SPHttpClientResponse) => {
        if (resp.ok) return resp.json();
        return resp.json().then((err: any) => {
          throw new Error(err && err.error && err.error.message ? err.error.message : `Erro ${resp.status}`);
        });
      })
      .then((data: { value: IPerfilItem[] }) => {
        this.setState({ itens: data.value, carregando: false });
      })
      .catch((err: any) => {
        this.setState({ carregando: false });
        this.exibirNotificacao(err.message, 'error');
      });
  }

  private buscarPessoas = (filtro: string): Promise<IPersonaUsuario[]> => {
    if (!filtro || filtro.length < 2) return Promise.resolve([]);
    const filtroEscapado = filtro.replace(/'/g, "''");
    const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/siteusers?$filter=startswith(Title,'${filtroEscapado}')&$select=Id,Title,Email&$top=8`;
    return this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => r.json())
      .then((data: { value: any[] }) =>
        data.value.map(u => ({ spId: u.Id, text: u.Title, secondaryText: u.Email } as IPersonaUsuario))
      )
      .catch((): IPersonaUsuario[] => []);
  }

  private fecharFormulario = (): void => {
    this.setState({ mostrarFormulario: false, erroFormulario: '' });
  }

  private abrirFormularioNovo = (): void => {
    this.setState({
      mostrarFormulario: true, itemAtual: null,
      formNivel: '', formValidade: '', formDescricao: '', formPessoa: [], erroFormulario: ''
    });
  }

  private abrirFormularioEdicao = (item: IPerfilItem): void => {
    const formPessoa: IPersonaUsuario[] = item.Nome && item.Nome.Title
      ? [{ spId: item.Nome.Id, text: item.Nome.Title } as IPersonaUsuario]
      : [];

    this.setState({
      mostrarFormulario: true, itemAtual: item,
      formNivel: item.N_x00ed_vel || '',
      formValidade: item.Validade ? item.Validade.split('T')[0] : '',
      formDescricao: item.Descri_x00e7__x00e3_o || '',
      formPessoa, erroFormulario: ''
    });
  }

  private pedirConfirmacaoExclusao = (item: IPerfilItem): void => {
    this.setState({ itemParaExcluir: item });
  }

  private confirmarExclusao = (): void => {
    const { itemParaExcluir } = this.state;
    if (!itemParaExcluir) return;

    this.setState({ itemParaExcluir: null });

    this.props.context.spHttpClient.post(`${this.urlLista}/items(${itemParaExcluir.ID})`, SPHttpClient.configurations.v1, {
      headers: { 'odata-version': '', 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' }
    })
    .then((resp: SPHttpClientResponse) => {
      if (resp.ok) {
        this.exibirNotificacao('Perfil excluído com sucesso.', 'info');
        this.carregarItens();
      } else {
        throw new Error('Erro ao excluir perfil.');
      }
    })
    .catch((err: any) => this.exibirNotificacao(err.message, 'error'));
  }

  private salvar = (): void => {
    const { itemAtual, formNivel, formValidade, formDescricao, formPessoa } = this.state;
    const editando = !!itemAtual;

    const corpo: any = {
      'N_x00ed_vel': formNivel || null,
      'Validade': formValidade || null,
      'Descri_x00e7__x00e3_o': formDescricao || null
    };
    if (formPessoa.length > 0 && formPessoa[0].spId) {
      corpo['NomeId'] = formPessoa[0].spId;
    }

    this.setState({ salvando: true });

    const url = editando ? `${this.urlLista}/items(${itemAtual.ID})` : `${this.urlLista}/items`;

    this.props.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'odata-version': '',
        ...(editando ? { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' } : {})
      },
      body: JSON.stringify(corpo)
    })
    .then((resp: SPHttpClientResponse) => {
      if (resp.ok) {
        this.setState({ salvando: false, mostrarFormulario: false, erroFormulario: '' });
        this.exibirNotificacao(editando ? 'Perfil atualizado com sucesso!' : 'Perfil criado com sucesso!', 'success');
        this.carregarItens();
      } else {
        return resp.json().then((err: any) => {
          throw new Error(err && err.error && err.error.message ? err.error.message : `Erro ${resp.status}`);
        });
      }
    })
    .catch((err: any) => this.setState({ erroFormulario: err.message, salvando: false }));
  }

  private ordenarPor = (coluna: string): void => {
    const { colunaOrdem, direcaoOrdem } = this.state;
    const novaDirecao = colunaOrdem === coluna && direcaoOrdem === 'asc' ? 'desc' : 'asc';
    this.setState({ colunaOrdem: coluna, direcaoOrdem: novaDirecao, paginaAtual: 1 });
  }

  private iconeOrdenacao = (coluna: string): string => {
    if (this.state.colunaOrdem !== coluna) return '';
    return this.state.direcaoOrdem === 'asc' ? ' ↑' : ' ↓';
  }

  private obterItensFiltrados = (): IPerfilItem[] => {
    const { itens, filtroNome, filtroNivel, colunaOrdem, direcaoOrdem } = this.state;

    const filtrados = itens.filter(item => {
      const nome = (item.Nome && item.Nome.Title) || '';
      const nomeOk = !filtroNome || nome.toLowerCase().indexOf(filtroNome.toLowerCase()) !== -1;
      const nivelOk = !filtroNivel || item.N_x00ed_vel === filtroNivel;
      return nomeOk && nivelOk;
    });

    if (!colunaOrdem) return filtrados;

    return filtrados.sort((a, b) => {
      let va = '', vb = '';
      if (colunaOrdem === 'Nome')     { va = (a.Nome && a.Nome.Title) || ''; vb = (b.Nome && b.Nome.Title) || ''; }
      else if (colunaOrdem === 'Nivel')    { va = a.N_x00ed_vel || ''; vb = b.N_x00ed_vel || ''; }
      else if (colunaOrdem === 'Validade') { va = a.Validade || '';   vb = b.Validade || ''; }
      if (va < vb) return direcaoOrdem === 'asc' ? -1 : 1;
      if (va > vb) return direcaoOrdem === 'asc' ? 1 : -1;
      return 0;
    });
  }

  public render(): React.ReactElement<ICadastroPerfilProps> {
    const {
      carregando, filtroNome, filtroNivel,
      paginaAtual, itensPorPagina, mostrarFormulario, itemAtual,
      formNivel, formValidade, formDescricao, formPessoa,
      erroFormulario, salvando, itemParaExcluir, notificacao
    } = this.state;

    const itensFiltrados = this.obterItensFiltrados();
    const totalPaginas = Math.max(1, Math.ceil(itensFiltrados.length / itensPorPagina));
    const itensPagina = itensFiltrados.slice((paginaAtual - 1) * itensPorPagina, paginaAtual * itensPorPagina);
    const nomePessoa = (item: IPerfilItem) => (item.Nome && item.Nome.Title) || '—';

    if (carregando) {
      return <div className={styles.cadastroPerfil}><Spinner size={SpinnerSize.large} label="Carregando..." /></div>;
    }

    return (
      <div className={styles.cadastroPerfil}>
        <h2>Gerenciamento de Perfis</h2>

        {notificacao && (
          <div className={
            notificacao.tipo === 'success' ? styles.toastSuccess
            : notificacao.tipo === 'error' ? styles.toastError
            : styles.toastInfo
          }>
            <span>{notificacao.mensagem}</span>
            <IconButton iconProps={{ iconName: 'Cancel' }} onClick={() => this.setState({ notificacao: null })} />
          </div>
        )}

        <div className={styles.toolbar}>
          <div className={styles.filterGroup}>
            <div className={styles.filterField}>
              <TextField
                label="Filtrar por Nome"
                value={filtroNome}
                onChange={(_, v) => this.setState({ filtroNome: v || '', paginaAtual: 1 })}
                placeholder="Digite para filtrar..."
              />
            </div>
            <div className={styles.filterField}>
              <Dropdown
                label="Nível"
                selectedKey={filtroNivel}
                options={opcoesNivelFiltro}
                onChange={(_, o) => this.setState({ filtroNivel: o ? String(o.key) : '', paginaAtual: 1 })}
              />
            </div>
            <DefaultButton
              text="Limpar Filtros"
              onClick={() => this.setState({ filtroNome: '', filtroNivel: '', paginaAtual: 1 })}
            />
          </div>
          <PrimaryButton text="+ Adicionar" onClick={this.abrirFormularioNovo} />
        </div>

        <table>
          <thead>
            <tr>
              <th className={styles.sortable} onClick={() => this.ordenarPor('Nome')}>Nome{this.iconeOrdenacao('Nome')}</th>
              <th className={styles.sortable} onClick={() => this.ordenarPor('Nivel')}>Nível{this.iconeOrdenacao('Nivel')}</th>
              <th className={styles.sortable} onClick={() => this.ordenarPor('Validade')}>Validade{this.iconeOrdenacao('Validade')}</th>
              <th>Descrição</th>
              <th>Ações</th>
            </tr>
          </thead>
          <tbody>
            {itensPagina.length === 0 && (
              <tr className={styles.emptyRow}><td colSpan={5}>Nenhum item encontrado.</td></tr>
            )}
            {itensPagina.map(item => (
              <tr key={item.ID}>
                <td>{nomePessoa(item)}</td>
                <td>{item.N_x00ed_vel || '—'}</td>
                <td>{item.Validade ? new Date(item.Validade).toLocaleDateString('pt-BR') : '—'}</td>
                <td>{item.Descri_x00e7__x00e3_o || '—'}</td>
                <td className={styles.actionCell}>
                  <DefaultButton text="Editar" onClick={() => this.abrirFormularioEdicao(item)} style={{ marginRight: 6 }} />
                  <DefaultButton text="Excluir" onClick={() => this.pedirConfirmacaoExclusao(item)} className={styles.btnDelete} />
                </td>
              </tr>
            ))}
          </tbody>
        </table>

        <div className={styles.pagination}>
          <DefaultButton text="← Anterior" disabled={paginaAtual === 1} onClick={() => this.setState({ paginaAtual: paginaAtual - 1 })} />
          <span>Página {paginaAtual} de {totalPaginas}</span>
          <DefaultButton text="Próxima →" disabled={paginaAtual >= totalPaginas} onClick={() => this.setState({ paginaAtual: paginaAtual + 1 })} />
        </div>

        <Modal
          isOpen={mostrarFormulario}
          onDismiss={this.fecharFormulario}
          isBlocking={salvando}
          containerClassName={styles.modalContainer}
        >
          <div className={styles.modalHeader}>
            <h3>{itemAtual ? 'Editar Perfil' : 'Novo Perfil'}</h3>
            <IconButton iconProps={{ iconName: 'Cancel' }} onClick={this.fecharFormulario} disabled={salvando} />
          </div>

          <div className={styles.modalBody}>
            {erroFormulario && (
              <div className={styles.formField}>
                <MessageBar messageBarType={MessageBarType.error} onDismiss={() => this.setState({ erroFormulario: '' })}>
                  {erroFormulario}
                </MessageBar>
              </div>
            )}

            <div className={styles.formField}>
              <label className={styles.fieldLabel}>Nome (pessoa)</label>
              <NormalPeoplePicker
                onResolveSuggestions={this.buscarPessoas}
                selectedItems={formPessoa}
                onChange={(items) => this.setState({ formPessoa: (items || []) as IPersonaUsuario[] })}
                itemLimit={1}
                resolveDelay={300}
                pickerSuggestionsProps={{ suggestionsHeaderText: 'Pessoas sugeridas', noResultsFoundText: 'Nenhum resultado' }}
              />
            </div>

            <div className={styles.formField}>
              <Dropdown
                label="Nível"
                selectedKey={formNivel}
                options={opcoesNivel}
                onChange={(_, o) => this.setState({ formNivel: o ? String(o.key) : '' })}
              />
            </div>

            <div className={styles.formField}>
              <TextField label="Validade" type="date" value={formValidade} onChange={(_, v) => this.setState({ formValidade: v || '' })} />
            </div>

            <div className={styles.formField}>
              <TextField label="Descrição" multiline rows={4} value={formDescricao} onChange={(_, v) => this.setState({ formDescricao: v || '' })} />
            </div>
          </div>

          <div className={styles.modalFooter}>
            <PrimaryButton text={salvando ? 'Salvando...' : 'Salvar'} onClick={this.salvar} disabled={salvando} />
            <DefaultButton text="Cancelar" onClick={this.fecharFormulario} disabled={salvando} />
          </div>
        </Modal>

        <Dialog
          hidden={!itemParaExcluir}
          onDismiss={() => this.setState({ itemParaExcluir: null })}
          dialogContentProps={{
            type: DialogType.normal,
            title: 'Excluir perfil',
            subText: itemParaExcluir
              ? `Tem certeza que deseja excluir o perfil de "${nomePessoa(itemParaExcluir)}"? Esta ação não pode ser desfeita.`
              : ''
          }}
          modalProps={{ isBlocking: true }}
        >
          <DialogFooter>
            <PrimaryButton text="Excluir" onClick={this.confirmarExclusao} className={styles.btnDeletePrimary} />
            <DefaultButton text="Cancelar" onClick={() => this.setState({ itemParaExcluir: null })} />
          </DialogFooter>
        </Dialog>
      </div>
    );
  }
}
