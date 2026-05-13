import * as React from 'react';
import { escape } from '@microsoft/sp-lodash-subset';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import styles from './GestorComex.module.scss';
import type { IGestorComexProps } from './IGestorComexProps';

interface IListAttachment {
  FileName: string;
  ServerRelativeUrl: string;
}

interface IODataPayload<T> {
  value?: T[];
  d?: {
    results?: T[];
    Id?: number;
    Choices?: {
      results?: string[];
    };
  };
  Choices?: string[];
  Id?: number;
}

interface ISharePointUser {
  Title?: string;
}

interface IRegistroComex {
  Id: number;
  Title: string;
  TipoDocumento: string;
  Estado: string;
  TotalOperaciones?: number;
  Created?: string;
  Modified?: string;
  AuthorTitle: string;
  EditorTitle: string;
  AttachmentFiles: IListAttachment[];
}

interface IGestorComexState {
  isLoadingOptions: boolean;
  isLoadingRecords: boolean;
  isSubmitting: boolean;
  isSavingEdit: boolean;
  isDeleting: boolean;
  transitioningStatusItemId?: number;
  tipoDocumentoOptions: string[];
  estadoOptions: string[];
  records: IRegistroComex[];
  recordsError?: string;
  submitError?: string;
  submitSuccess?: string;
  isModalOpen: boolean;
  title: string;
  titleError?: string;
  selectedTipoDocumento: string;
  totalOperaciones: string;
  totalOperacionesError?: string;
  selectedPdf?: File;
  fileError?: string;
  isEditModalOpen: boolean;
  editingItemId?: number;
  editCanModify: boolean;
  editCurrentAttachments: IListAttachment[];
  editTitle: string;
  editTitleError?: string;
  editTipoDocumento: string;
  editEstado: string;
  editTotalOperaciones: string;
  editTotalOperacionesError?: string;
  editSelectedPdf?: File;
  editFileError?: string;
  pageSize: number;
  currentPage: number;
}

export default class GestorComex extends React.Component<IGestorComexProps, IGestorComexState> {
  private readonly _targetSiteServerRelativeUrl: string = '/sites/InnovacionYTransformacionDigital';
  private readonly _listServerRelativeUrl: string = '/sites/InnovacionYTransformacionDigital/Lists/GarantasBancosExterior';
  private readonly _tipoDocumentoField: string = 'TipoDocumento';
  private readonly _totalOperacionesField: string = 'TotalOperaciones';
  private readonly _estadoField: string = 'Estado';
  private readonly _fileInputRef: React.RefObject<HTMLInputElement> = React.createRef<HTMLInputElement>();

  public constructor(props: IGestorComexProps) {
    super(props);
    this.state = {
      isLoadingOptions: true,
      isLoadingRecords: true,
      isSubmitting: false,
      isSavingEdit: false,
      isDeleting: false,
      transitioningStatusItemId: undefined,
      tipoDocumentoOptions: [],
      estadoOptions: ['Ingresado', 'En Curso', 'Procesado'],
      records: [],
      isModalOpen: false,
      title: '',
      selectedTipoDocumento: '',
      totalOperaciones: '',
      isEditModalOpen: false,
      editCanModify: false,
      editCurrentAttachments: [],
      editTitle: '',
      editTipoDocumento: '',
      editEstado: 'Ingresado',
      editTotalOperaciones: '',
      editSelectedPdf: undefined,
      pageSize: 10,
      currentPage: 1
    };
  }

  public componentDidMount(): void {
    this._loadTipoDocumentoOptions().catch((error) => {
      const errorMessage: string = error instanceof Error ? error.message : 'No se pudieron cargar las opciones.';
      this.setState({ isLoadingOptions: false, submitError: errorMessage });
    });

    this._loadEstadoOptions().catch(() => {
      // Keep default static options if field cannot be read.
    });

    this._loadRecords().catch((error) => {
      const errorMessage: string = error instanceof Error ? error.message : 'No se pudieron cargar los registros.';
      this.setState({ isLoadingRecords: false, recordsError: errorMessage });
    });
  }

  public render(): React.ReactElement<IGestorComexProps> {
    const { hasTeamsContext, userDisplayName } = this.props;
    const {
      isLoadingRecords,
      isLoadingOptions,
      isSubmitting,
      isSavingEdit,
      isDeleting,
      tipoDocumentoOptions,
      records,
      recordsError,
      submitError,
      submitSuccess,
      isModalOpen,
      title,
      titleError,
      selectedTipoDocumento,
      totalOperaciones,
      totalOperacionesError,
      fileError,
      isEditModalOpen,
      editingItemId,
      editCanModify,
      editCurrentAttachments,
      editTitle,
      editTitleError,
      editTipoDocumento,
      editEstado,
      editTotalOperaciones,
      editTotalOperacionesError,
      editFileError,
      transitioningStatusItemId,
      pageSize,
      currentPage
    } = this.state;

    const totalPages: number = Math.max(1, Math.ceil(records.length / pageSize));
    const safeCurrentPage: number = Math.min(currentPage, totalPages);
    const startIndex: number = (safeCurrentPage - 1) * pageSize;
    const endIndex: number = startIndex + pageSize;
    const pagedRecords: IRegistroComex[] = records.slice(startIndex, endIndex);

    return (
      <section className={`${styles.gestorComex} ${hasTeamsContext ? styles.teams : ''}`}>
        <div className={styles.header}>
          <h2 className={styles.title}>Gestor Comex BdP</h2>
          <p className={styles.subtitle}>Hola, {escape(userDisplayName)}.</p>
        </div>

        <section className={styles.recordsSection}>
          <div className={styles.recordsHeader}>
            <h3 className={styles.recordsTitle}>Registros ingresados</h3>
            <div className={styles.recordsActions}>
              <button className={styles.actionPrimary} type="button" onClick={this._openCreateModal}>
                Nuevo
              </button>
            </div>
          </div>

          {recordsError && <p className={styles.errorBox}>{recordsError}</p>}
          {submitSuccess && <p className={styles.successBox}>{submitSuccess}</p>}

          <div className={styles.tableWrapper}>
            <table className={styles.recordsTable}>
              <thead>
                <tr>
                  <th>ID</th>
                  <th>Título</th>
                  <th>TipoDocumento</th>
                  <th>Estado</th>
                  <th>Total Operaciones (USD)</th>
                  <th>Datos adjuntos</th>
                  <th>Creado</th>
                  <th>Creado por</th>
                  <th>Modificado</th>
                  <th>Modificado por</th>
                  <th>Acciones</th>
                </tr>
              </thead>
              <tbody>
                {!isLoadingRecords && records.length === 0 && (
                  <tr>
                    <td colSpan={11} className={styles.emptyCell}>No hay registros para mostrar.</td>
                  </tr>
                )}

                {pagedRecords.map((record) => {
                  const firstAttachment: IListAttachment | undefined = record.AttachmentFiles[0];
                  return (
                    <tr key={record.Id}>
                      <td>
                        <button className={styles.idLink} type="button" onClick={() => this._openEditModal(record)}>
                          {record.Id}
                        </button>
                      </td>
                      <td>{record.Title || '-'}</td>
                      <td>{record.TipoDocumento || '-'}</td>
                      <td>{record.Estado || '-'}</td>
                      <td>{this._formatTotal(record.TotalOperaciones)}</td>
                      <td>
                        {firstAttachment ? (
                          <div className={styles.pdfCell}>
                            <span className={styles.pdfIcon}>PDF</span>
                            <span className={styles.pdfName}>{firstAttachment.FileName}</span>
                            <button
                              type="button"
                              className={styles.iconOutlinedButton}
                              title="Ver PDF"
                              aria-label="Ver PDF"
                              onClick={() => window.open(firstAttachment.ServerRelativeUrl, '_blank')}
                            >
                              <span className={styles.actionIcon} role="img" aria-label="Icono ver PDF">🔍</span>
                            </button>
                            <a
                              className={styles.iconOutlinedButton}
                              href={firstAttachment.ServerRelativeUrl}
                              download={firstAttachment.FileName}
                              title="Descargar PDF"
                              aria-label="Descargar PDF"
                            >
                              <span className={styles.actionIcon} role="img" aria-label="Icono descargar PDF">⬇</span>
                            </a>
                          </div>
                        ) : (
                          '-'
                        )}
                      </td>
                      <td>{this._formatDate(record.Created)}</td>
                      <td>{record.AuthorTitle || '-'}</td>
                      <td>{this._formatDate(record.Modified)}</td>
                      <td>{record.EditorTitle || '-'}</td>
                      <td>
                        <div className={styles.actionsCell}>
                          <button
                            type="button"
                            className={styles.iconOutlinedButton}
                            title="Editar"
                            aria-label="Editar registro"
                            onClick={() => this._openEditModal(record)}
                          >
                            <span className={styles.actionIcon} role="img" aria-label="Icono editar">✎</span>
                          </button>

                          <button
                            type="button"
                            className={styles.iconOutlinedButton}
                            title="Eliminar"
                            aria-label="Eliminar registro"
                            onClick={() => this._onDeleteRow(record.Id)}
                          >
                            <span className={styles.actionIcon} role="img" aria-label="Icono eliminar">🗑</span>
                          </button>
                          {record.Estado === 'En Curso' && (
                            <button
                              type="button"
                              className={styles.iconOutlinedButton}
                              onClick={() => this._onAdvanceStatus(record.Id, 'Procesado')}
                              disabled={transitioningStatusItemId === record.Id}
                              title="Procesar"
                              aria-label="Procesar registro"
                            >
                              <span className={styles.actionIcon} role="img" aria-label="Icono procesar">✔</span>
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className={styles.paginationBar}>
            <div className={styles.paginationGroup}>
              <span>Filas por página</span>
              <select value={pageSize} onChange={this._onPageSizeChange}>
                <option value="10">10</option>
                <option value="20">20</option>
                <option value="50">50</option>
              </select>
            </div>
            <div className={styles.paginationGroup}>
              <button type="button" className={styles.actionOutlined} onClick={this._goPrevPage} disabled={safeCurrentPage <= 1}>
                Anterior
              </button>
              <span>
                Página {safeCurrentPage} de {totalPages}
              </span>
              <button type="button" className={styles.actionOutlined} onClick={this._goNextPage} disabled={safeCurrentPage >= totalPages}>
                Siguiente
              </button>
            </div>
          </div>
        </section>

        {isModalOpen && (
          <div className={styles.modalOverlay} role="dialog" aria-modal="true">
            <div className={styles.modalCard}>
              <div className={styles.modalHeader}>
                <h4>Nuevo registro</h4>
                <button type="button" className={styles.modalClose} onClick={this._closeCreateModal}>x</button>
              </div>

              <form onSubmit={this._onCreateSubmit}>
                <div className={styles.field}>
                  <label htmlFor="titleModal">Título</label>
                  <input
                    id="titleModal"
                    type="text"
                    value={title}
                    onChange={this._onTitleChange}
                    disabled={isSubmitting}
                    required
                  />
                  {titleError && <span className={styles.errorText}>{titleError}</span>}
                </div>

                <div className={styles.field}>
                  <label htmlFor="tipoDocumentoModal">Tipo de documento</label>
                  <select id="tipoDocumentoModal" value={selectedTipoDocumento} onChange={this._onTipoDocumentoChange} disabled={isLoadingOptions || isSubmitting} required>
                    <option value="">Seleccione una opción</option>
                    {tipoDocumentoOptions.map((option) => (
                      <option key={option} value={option}>{option}</option>
                    ))}
                  </select>
                </div>

                <div className={styles.field}>
                  <label htmlFor="totalOperacionesModal">Total Operaciones (USD)</label>
                  <input
                    id="totalOperacionesModal"
                    type="text"
                    inputMode="decimal"
                    placeholder="Ej: 1500.25"
                    value={totalOperaciones}
                    onChange={this._onTotalOperacionesChange}
                    onBlur={this._validateCreateTotalField}
                    disabled={isSubmitting}
                    required
                  />
                  {totalOperacionesError && <span className={styles.errorText}>{totalOperacionesError}</span>}
                </div>

                <div className={styles.field}>
                  <label htmlFor="pdfFile">Archivo PDF</label>
                  <input
                    ref={this._fileInputRef}
                    id="pdfFile"
                    type="file"
                    accept="application/pdf,.pdf"
                    onChange={this._onFileChange}
                    disabled={isSubmitting}
                    required
                  />
                  {fileError && <span className={styles.errorText}>{fileError}</span>}
                </div>

                {submitError && <p className={styles.errorBox}>{submitError}</p>}

                <div className={styles.modalActions}>
                  <button className={styles.actionOutlined} type="button" onClick={this._closeCreateModal}>Cancelar</button>
                  <button className={styles.submitButton} type="submit" disabled={isSubmitting || isLoadingOptions}>
                    {isSubmitting ? 'Guardando...' : 'Guardar'}
                  </button>
                </div>
              </form>
            </div>
          </div>
        )}

        {isEditModalOpen && (
          <div className={styles.modalOverlay} role="dialog" aria-modal="true">
            <div className={styles.modalCard}>
              <div className={styles.modalHeader}>
                <h4>Editar registro #{editingItemId}</h4>
                <button type="button" className={styles.modalClose} onClick={this._closeEditModal}>x</button>
              </div>

              <form onSubmit={this._onSaveEdit}>
                {!editCanModify && (
                  <p className={styles.errorBox}>Este registro solo se puede editar cuando su Estado es Ingresado.</p>
                )}

                <div className={styles.field}>
                  <label htmlFor="editTitle">Título</label>
                  <input
                    id="editTitle"
                    type="text"
                    value={editTitle}
                    onChange={this._onEditTitleChange}
                    disabled={isSavingEdit || !editCanModify}
                    required
                  />
                  {editTitleError && <span className={styles.errorText}>{editTitleError}</span>}
                </div>

                <div className={styles.field}>
                  <label htmlFor="editTipoDocumento">Tipo de documento</label>
                  <select id="editTipoDocumento" value={editTipoDocumento} onChange={this._onEditTipoDocumentoChange} disabled={isSavingEdit || !editCanModify} required>
                    <option value="">Seleccione una opción</option>
                    {tipoDocumentoOptions.map((option) => (
                      <option key={`edit-${option}`} value={option}>{option}</option>
                    ))}
                  </select>
                </div>

                <div className={styles.field}>
                  <label>Estado</label>
                  <input type="text" value={editEstado} disabled />
                </div>

                <div className={styles.field}>
                  <label htmlFor="editTotalOperaciones">Total Operaciones (USD)</label>
                  <input
                    id="editTotalOperaciones"
                    type="text"
                    inputMode="decimal"
                    value={editTotalOperaciones}
                    onChange={this._onEditTotalOperacionesChange}
                    onBlur={this._validateEditTotalField}
                    disabled={isSavingEdit || !editCanModify}
                    required
                  />
                  {editTotalOperacionesError && <span className={styles.errorText}>{editTotalOperacionesError}</span>}
                </div>

                <div className={styles.field}>
                  <label htmlFor="editPdfFile">Archivo PDF (reemplazo)</label>
                  {editCurrentAttachments.length > 0 ? (
                    <span>
                      Actual:{' '}
                      <a href={editCurrentAttachments[0].ServerRelativeUrl} target="_blank" rel="noreferrer">
                        {editCurrentAttachments[0].FileName}
                      </a>
                    </span>
                  ) : (
                    <span>Actual: sin adjunto</span>
                  )}
                  <input
                    id="editPdfFile"
                    type="file"
                    accept="application/pdf,.pdf"
                    onChange={this._onEditFileChange}
                    disabled={isSavingEdit || !editCanModify}
                  />
                  {editFileError && <span className={styles.errorText}>{editFileError}</span>}
                </div>

                {submitError && <p className={styles.errorBox}>{submitError}</p>}

                <div className={styles.modalActions}>
                  <button className={styles.dangerButton} type="button" onClick={this._onDeleteItem} disabled={isDeleting || isSavingEdit || !editCanModify}>
                    {isDeleting ? 'Eliminando...' : 'Eliminar'}
                  </button>
                  {editCanModify && editEstado === 'Ingresado' && editingItemId && (
                    <button
                      type="button"
                      className={styles.actionOutlined}
                      onClick={() => this._onAdvanceStatusFromModal(editingItemId, 'En Curso')}
                      disabled={transitioningStatusItemId === editingItemId || isSavingEdit || isDeleting}
                    >
                      ⮕ Enviar
                    </button>
                  )}
                  <button className={styles.actionOutlined} type="button" onClick={this._closeEditModal} disabled={isSavingEdit || isDeleting}>
                    Cancelar
                  </button>
                  <button className={styles.submitButton} type="submit" disabled={isSavingEdit || isDeleting || !editCanModify}>
                    {isSavingEdit ? 'Guardando...' : 'Guardar cambios'}
                  </button>
                </div>
              </form>
            </div>
          </div>
        )}
      </section>
    );
  }

  private readonly _onPageSizeChange = (event: React.ChangeEvent<HTMLSelectElement>): void => {
    this.setState({
      pageSize: Number(event.target.value),
      currentPage: 1
    });
  };

  private readonly _goPrevPage = (): void => {
    this.setState((prev) => ({ currentPage: Math.max(1, prev.currentPage - 1) }));
  };

  private readonly _goNextPage = (): void => {
    const totalPages: number = Math.max(1, Math.ceil(this.state.records.length / this.state.pageSize));
    this.setState((prev) => ({ currentPage: Math.min(totalPages, prev.currentPage + 1) }));
  };

  private readonly _openCreateModal = (): void => {
    this.setState({
      isModalOpen: true,
      title: '',
      titleError: undefined,
      selectedTipoDocumento: '',
      totalOperaciones: '',
      totalOperacionesError: undefined,
      selectedPdf: undefined,
      fileError: undefined,
      submitError: undefined
    });
    if (this._fileInputRef.current) {
      this._fileInputRef.current.value = '';
    }
  };

  private readonly _closeCreateModal = (): void => {
    this.setState({
      isModalOpen: false,
      isSubmitting: false,
      submitError: undefined
    });
  };

  private readonly _openEditModal = (record: IRegistroComex): void => {
    const editCanModify: boolean = record.Estado === 'Ingresado';
    this.setState({
      isEditModalOpen: true,
      editingItemId: record.Id,
      editCanModify,
      editCurrentAttachments: record.AttachmentFiles,
      editTitle: record.Title || '',
      editTitleError: undefined,
      editTipoDocumento: record.TipoDocumento,
      editEstado: record.Estado || 'Ingresado',
      editTotalOperaciones: typeof record.TotalOperaciones === 'number' ? record.TotalOperaciones.toFixed(2) : '',
      editTotalOperacionesError: undefined,
      editSelectedPdf: undefined,
      editFileError: undefined,
      submitError: undefined,
      submitSuccess: undefined
    });
  };

  private readonly _closeEditModal = (): void => {
    this.setState({
      isEditModalOpen: false,
      isSavingEdit: false,
      isDeleting: false,
      editingItemId: undefined,
      editCanModify: false,
      editCurrentAttachments: [],
      editTitle: '',
      editTitleError: undefined,
      editTipoDocumento: '',
      editEstado: 'Ingresado',
      editTotalOperaciones: '',
      editTotalOperacionesError: undefined,
      editSelectedPdf: undefined,
      editFileError: undefined,
      submitError: undefined
    });
  };

  private readonly _onTitleChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    this.setState({ title: event.target.value, titleError: undefined, submitError: undefined });
  };

  private readonly _onEditTitleChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    this.setState({ editTitle: event.target.value, editTitleError: undefined, submitError: undefined });
  };

  private readonly _onTipoDocumentoChange = (event: React.ChangeEvent<HTMLSelectElement>): void => {
    this.setState({ selectedTipoDocumento: event.target.value, submitError: undefined });
  };

  private readonly _onEditTipoDocumentoChange = (event: React.ChangeEvent<HTMLSelectElement>): void => {
    this.setState({ editTipoDocumento: event.target.value, submitError: undefined });
  };

  private readonly _onFileChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const selectedFile: File | undefined = event.target.files?.[0];
    const fileError: string | undefined = this._validatePdfFile(selectedFile);
    this.setState({ selectedPdf: selectedFile, fileError, submitError: undefined });
  };

  private readonly _onTotalOperacionesChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const onlyDigits: string = event.target.value.replace(/\D/g, '');
    this.setState({ totalOperaciones: onlyDigits, totalOperacionesError: undefined, submitError: undefined });
  };

  private readonly _onEditTotalOperacionesChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const onlyDigits: string = event.target.value.replace(/\D/g, '');
    this.setState({ editTotalOperaciones: onlyDigits, editTotalOperacionesError: undefined, submitError: undefined });
  };

  private readonly _onEditFileChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const selectedFile: File | undefined = event.target.files?.[0];
    const fileError: string | undefined = selectedFile ? this._validatePdfFile(selectedFile) : undefined;
    this.setState({
      editSelectedPdf: selectedFile,
      editFileError: fileError,
      submitError: undefined
    });
  };

  private readonly _validateCreateTotalField = (): void => {
    this.setState({ totalOperacionesError: this._validateTotalOperaciones(this.state.totalOperaciones) });
  };

  private readonly _validateEditTotalField = (): void => {
    this.setState({ editTotalOperacionesError: this._validateTotalOperaciones(this.state.editTotalOperaciones) });
  };

  private readonly _onCreateSubmit = async (event: React.FormEvent<HTMLFormElement>): Promise<void> => {
    event.preventDefault();

    const titleError: string | undefined = this._validateTitle(this.state.title);
    const totalError: string | undefined = this._validateTotalOperaciones(this.state.totalOperaciones);
    const fileError: string | undefined = this._validatePdfFile(this.state.selectedPdf);
    if (titleError || !this.state.selectedTipoDocumento || totalError || fileError || !this.state.selectedPdf) {
      this.setState({
        titleError,
        totalOperacionesError: totalError,
        fileError,
        submitError: 'Revise los campos obligatorios antes de guardar.'
      });
      return;
    }

    this.setState({ isSubmitting: true, submitError: undefined, submitSuccess: undefined });

    try {
      const itemId: number = await this._createListItem();
      await this._uploadAttachment(itemId, this.state.selectedPdf);
      await this._loadRecords();
      this.setState({
        isSubmitting: false,
        isModalOpen: false,
        submitSuccess: 'Registro creado correctamente.',
        selectedPdf: undefined
      });
    } catch (error) {
      const errorMessage: string = error instanceof Error ? error.message : 'No fue posible guardar el registro.';
      this.setState({ isSubmitting: false, submitError: errorMessage });
    }
  };

  private readonly _onSaveEdit = async (event: React.FormEvent<HTMLFormElement>): Promise<void> => {
    event.preventDefault();

    if (!this.state.editCanModify) {
      this.setState({ submitError: 'Solo se puede editar cuando Estado es Ingresado.' });
      return;
    }

    const editTitleError: string | undefined = this._validateTitle(this.state.editTitle);
    const totalError: string | undefined = this._validateTotalOperaciones(this.state.editTotalOperaciones);
    const editFileError: string | undefined = this.state.editSelectedPdf ? this._validatePdfFile(this.state.editSelectedPdf) : undefined;
    if (!this.state.editingItemId || editTitleError || !this.state.editTipoDocumento || totalError || editFileError) {
      this.setState({
        editTitleError,
        editTotalOperacionesError: totalError,
        editFileError,
        submitError: 'Revise los campos obligatorios antes de guardar.'
      });
      return;
    }

    this.setState({ isSavingEdit: true, submitError: undefined, submitSuccess: undefined });

    try {
      await this._updateListItem(this.state.editingItemId);
      if (this.state.editSelectedPdf) {
        await this._replaceAttachment(this.state.editingItemId, this.state.editSelectedPdf, this.state.editCurrentAttachments);
      }
      await this._loadRecords();
      this.setState({
        isSavingEdit: false,
        isEditModalOpen: false,
        editingItemId: undefined,
        submitSuccess: 'Registro actualizado correctamente.'
      });
    } catch (error) {
      const errorMessage: string = error instanceof Error ? error.message : 'No fue posible actualizar el registro.';
      this.setState({ isSavingEdit: false, submitError: errorMessage });
    }
  };

  private readonly _onDeleteItem = async (): Promise<void> => {
    if (!this.state.editingItemId) {
      return;
    }

    if (!confirm(`¿Eliminar el registro ${this.state.editingItemId}?`)) {
      return;
    }

    this.setState({ isDeleting: true, submitError: undefined, submitSuccess: undefined });

    try {
      await this._deleteListItem(this.state.editingItemId);
      await this._loadRecords();
      this.setState({
        isDeleting: false,
        isEditModalOpen: false,
        editingItemId: undefined,
        submitSuccess: 'Registro eliminado correctamente.'
      });
    } catch (error) {
      const errorMessage: string = error instanceof Error ? error.message : 'No fue posible eliminar el registro.';
      this.setState({ isDeleting: false, submitError: errorMessage });
    }
  };

  private readonly _onDeleteRow = async (itemId: number): Promise<void> => {
    if (!confirm(`¿Eliminar el registro ${itemId}?`)) {
      return;
    }

    this.setState({ submitError: undefined, submitSuccess: undefined });
    try {
      await this._deleteListItem(itemId);
      await this._loadRecords();
      this.setState({ submitSuccess: 'Registro eliminado correctamente.' });
    } catch (error) {
      const errorMessage: string = error instanceof Error ? error.message : 'No fue posible eliminar el registro.';
      this.setState({ submitError: errorMessage });
    }
  };

  private readonly _onAdvanceStatus = async (itemId: number, nextStatus: string): Promise<void> => {
    this.setState({ transitioningStatusItemId: itemId, submitError: undefined, submitSuccess: undefined });
    try {
      await this._updateItemStatus(itemId, nextStatus);
      await this._loadRecords();
      this.setState({
        transitioningStatusItemId: undefined,
        submitSuccess: `Estado actualizado a ${nextStatus}.`
      });
    } catch (error) {
      const errorMessage: string = error instanceof Error ? error.message : 'No fue posible actualizar el estado.';
      this.setState({ transitioningStatusItemId: undefined, submitError: errorMessage });
    }
  };

  private readonly _onAdvanceStatusFromModal = async (itemId: number, nextStatus: string): Promise<void> => {
    await this._onAdvanceStatus(itemId, nextStatus);
    this._closeEditModal();
  };

  private async _loadTipoDocumentoOptions(): Promise<void> {
    const choices: string[] = await this._readChoiceField(this._tipoDocumentoField);
    this.setState({
      isLoadingOptions: false,
      tipoDocumentoOptions: choices
    });
  }

  private async _loadEstadoOptions(): Promise<void> {
    try {
      const choices: string[] = await this._readChoiceField(this._estadoField);
      if (choices.length > 0) {
        this.setState({ estadoOptions: choices });
      }
    } catch {
      // Keep fallback options.
    }
  }

  private async _readChoiceField(fieldInternalName: string): Promise<string[]> {
    const endpoint: string = `${this._getTargetWebAbsoluteUrl()}/_api/web/getList('${this._escapeODataLiteral(this._listServerRelativeUrl)}')/fields/getbyinternalnameortitle('${this._escapeODataLiteral(fieldInternalName)}')?$select=Choices&$format=json`;
    const response: SPHttpClientResponse = await this.props.spHttpClient.get(
      endpoint,
      SPHttpClient.configurations.v1,
      { headers: this._readHeaders() }
    );

    if (!response.ok) {
      throw new Error(`No se pudo leer ${fieldInternalName}. Código ${response.status}.`);
    }

    const payload: IODataPayload<unknown> = await response.json();
    const choices: unknown = payload?.Choices ?? payload?.d?.Choices?.results;
    return Array.isArray(choices) ? choices as string[] : [];
  }

  private async _loadRecords(): Promise<void> {
    this.setState({ isLoadingRecords: true, recordsError: undefined });

    try {
      const endpoint: string = `${this._getTargetWebAbsoluteUrl()}/_api/web/getList('${this._escapeODataLiteral(this._listServerRelativeUrl)}')/items?$select=Id,Title,Created,Modified,${this._tipoDocumentoField},${this._estadoField},${this._totalOperacionesField},Author/Title,Editor/Title,AttachmentFiles/FileName,AttachmentFiles/ServerRelativeUrl&$expand=Author,Editor,AttachmentFiles&$orderby=Id desc&$format=json`;
      const response: SPHttpClientResponse = await this.props.spHttpClient.get(
        endpoint,
        SPHttpClient.configurations.v1,
        { headers: this._readHeaders() }
      );

      if (!response.ok) {
        throw new Error(`No se pudo leer la tabla de registros. Código ${response.status}.`);
      }

      const payload: IODataPayload<Record<string, unknown>> = await response.json();
      const items: Array<Record<string, unknown>> = this._extractArray(payload);
      const parsedRecords: IRegistroComex[] = items.map((item) => {
        const rawAttachments: unknown = item.AttachmentFiles;
        const attachmentFiles: IListAttachment[] = Array.isArray(rawAttachments)
          ? rawAttachments as IListAttachment[]
          : this._extractArray(rawAttachments as IODataPayload<IListAttachment>);
        const author: ISharePointUser = (item.Author as ISharePointUser) ?? {};
        const editor: ISharePointUser = (item.Editor as ISharePointUser) ?? {};

        return {
          Id: Number(item.Id),
          Title: String(item.Title ?? ''),
          TipoDocumento: String(item[this._tipoDocumentoField] ?? ''),
          Estado: String(item[this._estadoField] ?? ''),
          TotalOperaciones: this._parseNumber(item[this._totalOperacionesField]),
          Created: typeof item.Created === 'string' ? item.Created : undefined,
          Modified: typeof item.Modified === 'string' ? item.Modified : undefined,
          AuthorTitle: author.Title ?? '',
          EditorTitle: editor.Title ?? '',
          AttachmentFiles: attachmentFiles
        };
      });

      this.setState((prev) => {
        const totalPages: number = Math.max(1, Math.ceil(parsedRecords.length / prev.pageSize));
        return {
          isLoadingRecords: false,
          records: parsedRecords,
          currentPage: Math.min(prev.currentPage, totalPages)
        };
      });
    } catch (error) {
      const errorMessage: string = error instanceof Error ? error.message : 'No se pudieron cargar los registros.';
      this.setState({ isLoadingRecords: false, recordsError: errorMessage });
    }
  }

  private async _createListItem(): Promise<number> {
    const endpoint: string = `${this._getTargetWebAbsoluteUrl()}/_api/web/getList('${this._escapeODataLiteral(this._listServerRelativeUrl)}')/items?$format=json`;
    const payload: Record<string, string | number> = {
      Title: this.state.title.trim(),
      [this._tipoDocumentoField]: this.state.selectedTipoDocumento,
      [this._estadoField]: 'Ingresado',
      [this._totalOperacionesField]: Number(this.state.totalOperaciones)
    };

    const response: SPHttpClientResponse = await this.props.spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: this._writeHeaders(),
        body: JSON.stringify(payload)
      }
    );

    if (!response.ok) {
      const errorBody: string = await response.text();
      throw new Error(`No se pudo crear el elemento (${response.status}). ${errorBody}`);
    }

    const createdItem: IODataPayload<unknown> = await response.json();
    return Number(createdItem?.Id ?? createdItem?.d?.Id);
  }

  private async _updateListItem(itemId: number): Promise<void> {
    const endpoint: string = `${this._getTargetWebAbsoluteUrl()}/_api/web/getList('${this._escapeODataLiteral(this._listServerRelativeUrl)}')/items(${itemId})?$format=json`;
    const payload: Record<string, string | number> = {
      Title: this.state.editTitle.trim(),
      [this._tipoDocumentoField]: this.state.editTipoDocumento,
      [this._totalOperacionesField]: Number(this.state.editTotalOperaciones)
    };

    const response: SPHttpClientResponse = await this.props.spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: {
          ...this._writeHeaders(),
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE'
        },
        body: JSON.stringify(payload)
      }
    );

    if (!response.ok) {
      const errorBody: string = await response.text();
      throw new Error(`No se pudo actualizar el elemento (${response.status}). ${errorBody}`);
    }
  }

  private async _updateItemStatus(itemId: number, nextStatus: string): Promise<void> {
    const endpoint: string = `${this._getTargetWebAbsoluteUrl()}/_api/web/getList('${this._escapeODataLiteral(this._listServerRelativeUrl)}')/items(${itemId})?$format=json`;
    const payload: Record<string, string> = {
      [this._estadoField]: nextStatus
    };

    const response: SPHttpClientResponse = await this.props.spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: {
          ...this._writeHeaders(),
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE'
        },
        body: JSON.stringify(payload)
      }
    );

    if (!response.ok) {
      const errorBody: string = await response.text();
      throw new Error(`No se pudo actualizar estado (${response.status}). ${errorBody}`);
    }
  }

  private async _deleteListItem(itemId: number): Promise<void> {
    const endpoint: string = `${this._getTargetWebAbsoluteUrl()}/_api/web/getList('${this._escapeODataLiteral(this._listServerRelativeUrl)}')/items(${itemId})?$format=json`;
    const response: SPHttpClientResponse = await this.props.spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: {
          ...this._readHeaders(),
          'IF-MATCH': '*',
          'X-HTTP-Method': 'DELETE'
        }
      }
    );

    if (!response.ok) {
      const errorBody: string = await response.text();
      throw new Error(`No se pudo eliminar el elemento (${response.status}). ${errorBody}`);
    }
  }

  private async _replaceAttachment(itemId: number, newFile: File, existingAttachments: IListAttachment[]): Promise<void> {
    for (const attachment of existingAttachments) {
      await this._deleteAttachment(itemId, attachment.FileName);
    }
    await this._uploadAttachment(itemId, newFile);
  }

  private async _deleteAttachment(itemId: number, fileName: string): Promise<void> {
    const endpoint: string = `${this._getTargetWebAbsoluteUrl()}/_api/web/getList('${this._escapeODataLiteral(this._listServerRelativeUrl)}')/items(${itemId})/AttachmentFiles/getByFileName('${this._escapeODataLiteral(fileName)}')?$format=json`;
    const response: SPHttpClientResponse = await this.props.spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: {
          ...this._readHeaders(),
          'IF-MATCH': '*',
          'X-HTTP-Method': 'DELETE'
        }
      }
    );

    if (!response.ok) {
      const errorBody: string = await response.text();
      throw new Error(`No se pudo reemplazar adjunto (${response.status}). ${errorBody}`);
    }
  }

  private async _uploadAttachment(itemId: number, file: File): Promise<void> {
    const fileContent: ArrayBuffer = await file.arrayBuffer();
    const endpoint: string = `${this._getTargetWebAbsoluteUrl()}/_api/web/getList('${this._escapeODataLiteral(this._listServerRelativeUrl)}')/items(${itemId})/AttachmentFiles/add(FileName='${this._escapeODataLiteral(file.name)}')?$format=json`;
    const response: SPHttpClientResponse = await this.props.spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      { headers: this._readHeaders(), body: fileContent }
    );

    if (!response.ok) {
      const errorBody: string = await response.text();
      throw new Error(`No se pudo subir el PDF (${response.status}). ${errorBody}`);
    }
  }

  private _validatePdfFile(file?: File): string | undefined {
    if (!file) {
      return 'Debe seleccionar un archivo PDF.';
    }

    const lowerName: string = file.name.toLowerCase();
    const hasPdfExtension: boolean = lowerName.slice(-4) === '.pdf';
    const isPdf: boolean = file.type === 'application/pdf' || hasPdfExtension;
    if (!isPdf) {
      return 'Solo se permiten archivos PDF.';
    }

    return undefined;
  }

  private _validateTitle(value: string): string | undefined {
    if (!value.trim()) {
      return 'Título es obligatorio.';
    }
    return undefined;
  }

  private _validateTotalOperaciones(value: string): string | undefined {
    const normalizedValue: string = value.trim();
    if (!normalizedValue) {
      return 'Total Operaciones es obligatorio.';
    }

    if (!/^\d+$/.test(normalizedValue)) {
      return 'Total Operaciones solo admite números.';
    }

    return undefined;
  }

  private _parseNumber(value: unknown): number | undefined {
    const parsedValue: number = typeof value === 'number' ? value : Number(value);
    return isNaN(parsedValue) ? undefined : parsedValue;
  }

  private _formatTotal(value?: number): string {
    if (typeof value !== 'number' || isNaN(value)) {
      return '-';
    }
    return `$ ${value.toFixed(2)}`;
  }

  private _formatDate(value?: string): string {
    if (!value) {
      return '-';
    }
    return new Date(value).toLocaleString('es-PE');
  }

  private _escapeODataLiteral(value: string): string {
    return value.replace(/'/g, "''");
  }

  private _getTargetWebAbsoluteUrl(): string {
    const baseHost: string = this.props.webAbsoluteUrl.split('/sites/')[0];
    return `${baseHost}${this._targetSiteServerRelativeUrl}`;
  }

  private _readHeaders(): Record<string, string> {
    return {
      Accept: 'application/json;odata=nometadata, application/json;odata=verbose, application/json'
    };
  }

  private _writeHeaders(): Record<string, string> {
    return {
      Accept: 'application/json;odata=nometadata, application/json;odata=verbose, application/json',
      'Content-Type': 'application/json;odata=nometadata'
    };
  }

  private _extractArray<T>(payload: IODataPayload<T> | unknown): T[] {
    const data: IODataPayload<T> = payload as IODataPayload<T>;
    if (Array.isArray(data?.value)) {
      return data.value as T[];
    }
    if (Array.isArray(data?.d?.results)) {
      return data.d.results as T[];
    }
    return [];
  }
}
