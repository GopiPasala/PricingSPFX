import { Version } from '@microsoft/sp-core-library';
import { type IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { SPHttpClient } from '@microsoft/sp-http';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPFI, spfi } from '@pnp/sp';
import { SPFx } from '@pnp/sp/behaviors/spfx';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/fields';
import '@pnp/sp/profiles';
import '@pnp/sp/site-users';
/* eslint-disable max-lines */
// eslint-disable-next-line @typescript-eslint/no-var-requires
const $: typeof import('jquery') = require('jquery');
// eslint-disable-next-line @typescript-eslint/no-var-requires
require('select2/dist/js/select2.full');
import 'select2/dist/css/select2.min.css';

// Toolbar buttons match Ventless form (Bootstrap + Font Awesome, bundled in SPFx).
// eslint-disable-next-line @typescript-eslint/no-var-requires
require('bootstrap/dist/css/bootstrap.min.css');
// eslint-disable-next-line @typescript-eslint/no-var-requires
require('font-awesome/css/font-awesome.min.css');

import styles from './PricingRequestCrudWebPart.module.scss';

type FormMode = 'new' | 'edit' | 'display';

type PersonPickerKey = 'submittedBy' | 'owner';

const QDRV4_MODELS_WEB_URL = 'https://fegconnect.sharepoint.com/sites/QDRv4';
const QDRV4_CREATE_REQUEST_URL = 'https://fegconnect.sharepoint.com/sites/QDRv4/SitePages/Create-Request.aspx';
const QDRV4_PRICING_DASHBOARD_URL = 'https://fegconnect.sharepoint.com/sites/QDRv4/SitePages/Pricing.aspx';
const DEFAULT_PRICING_LIST_TITLE = 'Pricing';

const DOC_TYPE_OPTIONS: string[] = [
  'QUOTE',
  'RELEASE',
  'DRAW CAD',
  'DRAW REVIT',
  'CUST INFO',
  'SAD',
  'DRAW CUST',
  'SPEC BID',
  'COMPET',
  'ENG INFO',
  'EXIST MACH',
  'COST INFO',
  'PHOTO',
  'CL VENT CHECKLIST',
  'FT ADV CHECKLIST',
  'SPEC CREDIT FORM',
  'DRAW P27'
];

interface IFieldMeta {
  title: string;
  internalName: string;
  typeAsString?: string;
  allowMultipleValues?: boolean;
}

interface IPricingDocument {
  EncodedAbsUrl?: string;
  FileLeafRef?: string;
  DocType?: string;
  Description0?: string;
  Project_x0020__x0023_?: string;
  Created?: string;
  Author?: { Title?: string };
}

interface ISelect2JQuery {
  data(key: string): unknown;
  trigger(eventName: string): ISelect2JQuery;
  select2(arg: 'destroy'): ISelect2JQuery;
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  select2(arg: 'close'): ISelect2JQuery;
  select2(options: { width: string; placeholder: string; multiple: boolean; closeOnSelect: boolean }): ISelect2JQuery;
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  on?: (evt: string, handler: (...args: any[]) => void) => void;
}

interface IPricingRequestCrudWebPartProps {
  requestListTitle: string;
  modelsListTitle: string;
  statusListTitle: string;
  numberingListTitle: string;
  documentsLibraryTitle: string;
  requestTypePageUrl: string;
  listPageUrl: string;
}

const FIELD_CANDIDATES: Record<string, string[]> = {
  pricing: ['Pricing'],
  receivedDate: ['Received Date Required Field', 'Received Date'],
  status: ['Status'],
  submittedBy: ['Submitted by'],
  owner: ['Owner'],
  dateComplete: ['Date Complete'],
  brand: ['Brand Required Field', 'Brand'],
  modelType: ['Model Type Required Field', 'Model Type', 'ModelType'],
  model: ['Model Required Field', 'Model'],
  aq: ['AQ'],
  catalog: ['Catalog'],
  configurator: ['Configurator'],
  masterList: ['Master List'],
  priceList: ['Price List'],
  description: ['Description Required Field', 'Description'],
  notes: ['Notes'],
  title: ['Title']
};

const DOC_PROJECT_FIELD_CANDIDATES: string[] = ['Project #', 'Project_x0020__x0023_'];

const MODELS_FIELD_CANDIDATES: Record<'brand' | 'modelType' | 'model', string[]> = {
  // Prefer explicit Brand column, but fall back to Title (common legacy shape).
  brand: ['Brand', 'Title'],
  modelType: ['Model Type', 'ModelType', 'Model Type Required Field'],
  model: ['Model', 'Model Required Field']
};

export default class PricingRequestCrudWebPart extends BaseClientSideWebPart<IPricingRequestCrudWebPartProps> {
  private _sp!: SPFI;
  /** QDRv4 site context (Pricing list + supporting lists live here). */
  private _qdrSp!: SPFI;
  private _modelsSp!: SPFI;
  private _mode: FormMode = 'new';
  private _fieldMetaPromise?: Promise<Record<string, IFieldMeta>>;
  private _docFieldMetaPromise?: Promise<Record<string, IFieldMeta>>;
  private _modelsFieldMetaPromise?: Promise<Record<string, IFieldMeta>>;
  private _modelsInternals?: { brandInternal: string; modelTypeInternal: string; modelInternal: string };
  private _initializing: boolean = false;
  private _select2Ready: boolean = false;

  /** Single-select person chips for Submitted by + Owner (same UX as QDR Requestor). */
  private _personChips: Record<PersonPickerKey, { displayName: string; identity: string; id?: number } | null> = {
    submittedBy: null,
    owner: null
  };
  private _personSuggestTimers: Partial<Record<PersonPickerKey, number>> = {};
  private _attModalFile: File | null = null;

  private _css(className: string): string {
    return ((styles as unknown as Record<string, string>)[className] || '').trim();
  }

  protected async onInit(): Promise<void> {
    await super.onInit();
    this._sp = spfi().using(SPFx(this.context));
    // Pricing list + Models come from QDRv4.
    this._qdrSp = spfi(QDRV4_MODELS_WEB_URL).using(SPFx(this.context));
    this._modelsSp = this._qdrSp;

    // Default targets (avoid old-site URLs).
    if (!this.properties.requestListTitle || !this.properties.requestListTitle.trim()) {
      this.properties.requestListTitle = DEFAULT_PRICING_LIST_TITLE;
    }
  }

  public render(): void {
    this._mode = this._getMode();
    this.domElement.innerHTML = this._renderShell();
    this._initializePage().catch(error => {
      this._showMessage(`Initialization failed: ${this._formatError(error)}`, 'danger');
    });
  }

  private async _initializePage(): Promise<void> {
    if (this._initializing) {
      return;
    }

    this._initializing = true;
    this._wireEvents();
    this._setLoading(true);
    this._showMessage('Loading pricing form...', 'info');

    try {
      await this._hydrateStatusOptions();
      await this._hydrateModelSource();
      this._applyDefaultPeople();

      if (this._mode === 'new') {
        this._setCurrentDate('receivedDate');
        this._setDefaultStatus();
      } else {
        await this._loadExistingItem();
      }

      await this._loadDocuments();
      this._syncStatusUi();
      this._applySelect2();
      this._bindPeoplePickers();
      this._bindAttachmentModalValidation();
      this._showMessage('', 'info');
    } catch (error) {
      this._showMessage(`Initialization failed: ${this._formatError(error)}`, 'danger');
    } finally {
      this._setLoading(false);
      this._initializing = false;
    }
  }

  private _renderShell(): string {
    const readOnly = this._mode === 'display';
    const docsUpload = this._mode === 'edit';
    const saveLabel = this._mode === 'edit' ? 'Update' : 'Save';
    const pricingReadOnly = this._mode !== 'new' ? 'readonly' : 'readonly';
    const statusDisabled = this._mode === 'display' ? 'disabled' : this._mode === 'new' ? 'disabled' : '';
    const notesHistoryStyle = this._mode === 'new' ? styles.hidden : '';
    const notesLabel = this._mode === 'edit' ? 'Notes' : 'Notes';

    return `
      <section class="${styles.pricingRequestCrud}">
        <div class="${styles.page}">
          <div class="${styles.outerRow}">
            <div class="${styles.outerSpacer}"></div>
            <div class="${styles.centerColumn}">
          <div class="${styles.toolbar}">
            <div class="${styles.toolbarGroup}">
              ${this._mode === 'display'
                ? `<button type="button" class="btn btn-labeled m-1" id="btnEdit"><span class="btn-label"><i class="fa fa-check"></i></span>Edit</button>`
                : `<button type="button" class="btn btn-labeled m-1" id="${this._mode === 'edit' ? 'btnUpdate' : 'btnSave'}"><span class="btn-label"><i class="fa fa-check"></i></span>${saveLabel}</button>`}
              <button type="button" class="btn btn-labeled m-1" id="btnClose"><span class="btn-label"><i class="fa fa-backward"></i></span>Close</button>
            </div>
            <div class="${styles.toolbarGroup}">
              <button type="button" class="btn btn-labeled m-1" id="btnBack"><span class="btn-label"><i class="fa fa-backward"></i></span>Request Type</button>
            </div>
          </div>

          <div id="message" class="${styles.message}"></div>
          <div id="requiredFields" class="${styles.requiredFields}"></div>

          <div class="${styles.card}">
            <div class="${styles.header}">
              <h2>Pricing / AQ Update Requests</h2>
            </div>

            <div class="${styles.content}">
              ${this._mode !== 'new' ? this._renderLegacyFullRow('Pricing', `<input id="pricingNumber" type="text" ${pricingReadOnly} />`) : ''}
              ${this._renderLegacyRow(
                'Received Date<span class="' + styles.requiredStar + '">*</span>',
                this._renderDateInput('receivedDate', 'mm/dd/yyyy', readOnly),
                'Status' + (this._mode === 'edit' ? `<span class="${styles.requiredStar}">*</span>` : ''),
                `<select id="status" ${statusDisabled}></select>`,
                styles.leftControlColumnWide,
                '',
                styles.rightControlColumnTight
              )}
              ${this._renderLegacyRow(
                'Submitted by<span class="' + styles.requiredStar + '">*</span>',
                this._renderPersonPicker('submittedBy', readOnly),
                `Date Complete<span id="dateCompleteRequired" class="${styles.requiredStar} ${styles.hidden}">*</span>`,
                this._renderDateInput('dateComplete', 'mm/dd/yyyy', readOnly),
                styles.leftControlColumnWide,
                '',
                styles.rightControlColumnTight
              )}
              ${this._renderLegacyAreasHeaderRow(
                'Brand:<span class="' + styles.requiredStar + '">*</span>',
                `<select id="brand" ${readOnly ? 'disabled' : ''}></select>`,
                styles.leftControlColumnWide,
                styles.middleSpacerColumnWide
              )}
              ${this._renderLegacyRow(
                'Model Type:<span class="' + styles.requiredStar + '">*</span>',
                `<select id="modelType" multiple ${readOnly ? 'disabled' : ''}></select>`,
                `AQ<span id="aqRequired" class="${styles.requiredStar} ${styles.hidden}">*</span>`,
                this._renderYesNo('aq', readOnly),
                styles.leftControlColumnWide,
                '',
                styles.rightControlColumnRadio
              )}
              ${this._renderLegacyRow(
                'Model:<span class="' + styles.requiredStar + '">*</span>',
                `<select id="model" multiple ${readOnly ? 'disabled' : ''}></select>`,
                `Catalog<span id="catalogRequired" class="${styles.requiredStar} ${styles.hidden}">*</span>`,
                this._renderYesNo('catalog', readOnly),
                styles.leftControlColumnWide,
                '',
                styles.rightControlColumnRadio
              )}
              ${this._renderLegacyRow(
                'Owner<span class="' + styles.requiredStar + '">*</span>',
                this._renderPersonPicker('owner', readOnly),
                `Configurator<span id="configuratorRequired" class="${styles.requiredStar} ${styles.hidden}">*</span>`,
                this._renderYesNo('configurator', readOnly),
                styles.leftControlColumnWide,
                '',
                styles.rightControlColumnRadio
              )}
              ${this._renderLegacyRightOnlyRow(
                `Master List<span id="masterListRequired" class="${styles.requiredStar} ${styles.hidden}">*</span>`,
                this._renderYesNo('masterList', readOnly),
                styles.leftControlColumnWide,
                '',
                styles.rightControlColumnRadio
              )}
              ${this._renderLegacyRightOnlyRow(
                `Price List<span id="priceListRequired" class="${styles.requiredStar} ${styles.hidden}">*</span>`,
                this._renderYesNo('priceList', readOnly),
                styles.leftControlColumnWide,
                '',
                styles.rightControlColumnRadio
              )}

              ${this._renderLegacyFullRow('Description<span class="' + styles.requiredStar + '">*</span>', `<textarea id="description" rows="4" ${readOnly ? 'disabled' : ''}></textarea>`)}

              ${this._mode === 'edit'
                ? `
                  <div class="${styles.legacyRow}">
                    <div class="${styles.labelColumn}">
                      <label class="${styles.label}">${notesLabel}</label>
                    </div>
                    <div class="${styles.notesSplitColumn}">
                      <textarea id="notesInput" rows="6" ${readOnly ? 'disabled' : ''}></textarea>
                    </div>
                    <div class="${styles.notesSplitColumn}">
                      <textarea id="notesHistory" rows="6" readonly class="${notesHistoryStyle}"></textarea>
                    </div>
                  </div>
                `
                : this._renderLegacyFullRow(notesLabel, `<textarea id="notesInput" rows="6" ${readOnly ? 'disabled' : ''}></textarea>`)}

              ${this._mode === 'new'
                ? ''
                : `
                  <div class="${styles.attachmentsHeading}">Attachments</div>
                  <div class="${styles.documentsBox}">
                    <div class="${docsUpload ? '' : styles.hidden}">
                      <button id="btnAddAttachment" class="${styles.legacyButton}" type="button">Add Attachment</button>
                    </div>
                    <table class="${styles.table}">
                      <thead>
                        <tr>
                          <th>Name</th>
                          <th>Doc Type</th>
                          <th>Description</th>
                          <th>Created</th>
                          <th>Author</th>
                        </tr>
                      </thead>
                      <tbody id="documentsBody">
                        <tr><td colspan="5">No documents loaded.</td></tr>
                      </tbody>
                    </table>
                  </div>
                  ${this._renderAttachmentModal(docsUpload)}
                `}
            </div>
          </div>
        </div>
            <div class="${styles.outerSpacer}"></div>
          </div>
        </div>
      </section>
    `;
  }

  private _renderAttachmentModal(enabled: boolean): string {
    const hidden = enabled ? '' : styles.hidden;
    const docTypeOptions = [''].concat(DOC_TYPE_OPTIONS)
      .map(v => `<option value="${this._escapeHtml(v)}">${this._escapeHtml(v)}</option>`)
      .join('');
    return `
      <div id="attModalBackdrop" class="${this._css('attModalBackdrop')} ${styles.hidden} ${hidden}" role="presentation" aria-hidden="true">
        <div class="${this._css('attModal')}" role="dialog" aria-modal="true" aria-label="Add Attachment">
          <div class="${this._css('attModalHeader')}">
            <div class="${this._css('attModalTitle')}">Add File</div>
          </div>
          <div class="${this._css('attModalBody')}">
            <div class="${this._css('attRow')}">
              <div class="${this._css('attLabel')}">Add File</div>
              <div class="${this._css('attControl')}">
                <input id="attFile" type="file" />
              </div>
              <div class="${this._css('attControlRight')}">
                <button id="attBtnUpload" class="${styles.legacyButton}" type="button">Upload</button>
              </div>
            </div>

            <div class="${this._css('attRow')}">
              <div class="${this._css('attLabel')}">Name<span class="${styles.requiredStar}">*</span></div>
              <div class="${this._css('attControlFull')}">
                <input id="attName" type="text" disabled />
              </div>
            </div>

            <div class="${this._css('attRow')}">
              <div class="${this._css('attLabel')}">Description</div>
              <div class="${this._css('attControlFull')}">
                <input id="attDesc" type="text" disabled />
              </div>
            </div>

            <div class="${this._css('attRow')}">
              <div class="${this._css('attLabel')}">Doc Type<span class="${styles.requiredStar}">*</span></div>
              <div class="${this._css('attControlFull')}">
                <select id="attDocType" disabled>${docTypeOptions}</select>
              </div>
            </div>

            <div class="${this._css('attRow')}">
              <div class="${this._css('attLabel')}">Project #<span class="${styles.requiredStar}">*</span></div>
              <div class="${this._css('attControlFull')}">
                <input id="attProject" type="text" disabled />
              </div>
            </div>

            <div class="${this._css('attActions')}">
              <button id="attBtnOk" class="${styles.legacyButton}" type="button" disabled>OK</button>
              <button id="attBtnCancel" class="${styles.legacyButton}" type="button">Cancel</button>
            </div>
          </div>
        </div>
      </div>
    `;
  }

  private _renderLegacyRow(
    leftLabel: string,
    leftControl: string,
    rightLabel: string,
    rightControl: string,
    leftControlClass?: string,
    spacerClass?: string,
    rightControlClass?: string,
    rightLabelClass?: string
  ): string {
    return `
      <div class="${styles.legacyRow}">
        <div class="${styles.labelColumn}">
          <label class="${styles.label}">${leftLabel}</label>
        </div>
        <div class="${styles.leftControlColumn} ${leftControlClass || ''}">
          ${leftControl}
        </div>
        <div class="${styles.middleSpacerColumn} ${spacerClass || ''}"></div>
        <div class="${styles.rightLabelColumn} ${rightLabelClass || ''}">
          <label class="${styles.label}">${rightLabel}</label>
        </div>
        <div class="${styles.rightControlColumn} ${rightControlClass || ''}">
          ${rightControl}
        </div>
      </div>
    `;
  }

  private _renderLegacyAreasHeaderRow(leftLabel: string, leftControl: string, leftControlClass?: string, spacerClass?: string): string {
    return `
      <div class="${styles.legacyRow}">
        <div class="${styles.labelColumn}">
          <label class="${styles.label}">${leftLabel}</label>
        </div>
        <div class="${styles.leftControlColumn} ${leftControlClass || ''}">
          ${leftControl}
        </div>
        <div class="${styles.middleSpacerColumn} ${spacerClass || ''}"></div>
        <div class="${styles.areasHeadingColumn}">
          <div class="${styles.sectionTitle}">Areas affected:</div>
        </div>
      </div>
    `;
  }

  private _renderLegacyRightOnlyRow(
    rightLabel: string,
    rightControl: string,
    leftControlClass?: string,
    spacerClass?: string,
    rightControlClass?: string
  ): string {
    return `
      <div class="${styles.legacyRow}">
        <div class="${styles.labelColumn}"></div>
        <div class="${styles.leftControlColumn} ${leftControlClass || ''}"></div>
        <div class="${styles.middleSpacerColumn} ${spacerClass || ''}"></div>
        <div class="${styles.rightLabelColumn}">
          <label class="${styles.label}">${rightLabel}</label>
        </div>
        <div class="${styles.rightControlColumn} ${rightControlClass || ''}">
          ${rightControl}
        </div>
      </div>
    `;
  }

  private _renderLegacyFullRow(label: string, control: string): string {
    return `
      <div class="${styles.legacyRow}">
        <div class="${styles.labelColumn}">
          <label class="${styles.label}">${label}</label>
        </div>
        <div class="${styles.fullControlColumn}">
          ${control}
        </div>
      </div>
    `;
  }

  private _renderDateInput(id: string, placeholder: string, readOnly: boolean): string {
    return `
      <div id="${id}Wrap" class="${styles.dateWrap}">
        <input id="${id}" type="text" placeholder="${placeholder}" ${readOnly ? 'disabled' : ''} />
        <input id="${id}Picker" type="date" class="${styles.datePickerOverlay}" ${readOnly ? 'disabled' : ''} tabindex="-1" aria-hidden="true" />
      </div>
    `;
  }

  private _renderYesNo(name: string, readOnly: boolean): string {
    return `
      <div class="${styles.radioRow}">
        <label><input type="radio" name="${name}" value="Yes" ${readOnly ? 'disabled' : ''} /> Yes</label>
        <label><input type="radio" name="${name}" value="No" ${readOnly ? 'disabled' : ''} /> No</label>
      </div>
    `;
  }

  private _renderPersonPicker(key: PersonPickerKey, readOnly: boolean): string {
    const label = key === 'submittedBy' ? 'Submitted by' : 'Owner';
    const disabled = readOnly ? 'disabled' : '';
    const inputPlaceholder = readOnly ? '' : 'Enter a name or email address...';
    return `
      <div class="${this._css('peoplePickerWrap')}">
        <div id="${key}PickerBox" class="${this._css('peoplePickerBox')}">
          <div id="${key}ResolvedRow" class="${this._css('peopleResolvedRow')} ${styles.hidden}">
            <div id="${key}ResolvedChips" class="${this._css('peopleResolvedChips')}"></div>
          </div>
          <input
            id="${key}"
            type="text"
            placeholder="${inputPlaceholder}"
            aria-label="${label}"
            autocomplete="off"
            ${disabled}
          />
        </div>
        <div id="${key}SuggestList" class="${this._css('peopleSuggestList')} ${styles.hidden}" role="listbox" aria-label="${label} suggestions"></div>
        <div id="${key}Validation" class="${this._css('peopleValidation')} ${styles.hidden}" aria-live="polite"></div>
      </div>
    `;
  }

  private _wireEvents(): void {
    this._byId('btnBack')?.addEventListener('click', () => this._goToRequestType());
    this._byId('btnClose')?.addEventListener('click', () => this._closeForm());
    this._byId('btnEdit')?.addEventListener('click', () => this._navigate('edit', this._getItemId()));
    this._byId('btnSave')?.addEventListener('click', () => this._handleCreateClick());
    this._byId('btnUpdate')?.addEventListener('click', () => this._handleUpdateClick());
    this._byId('btnAddAttachment')?.addEventListener('click', () => this._openAttachmentModal());
    this._byId('attBtnCancel')?.addEventListener('click', () => this._closeAttachmentModal());
    this._byId('attBtnOk')?.addEventListener('click', () => this._handleAttachmentOk());
    this._byId('attBtnUpload')?.addEventListener('click', () => this._handleAttachmentUploadClicked());
    this._byId('status')?.addEventListener('change', () => this._syncStatusUi());
    this._byId('brand')?.addEventListener('change', () => this._onBrandChanged());
    this._byId('modelType')?.addEventListener('change', () => this._onModelTypeChanged());
    this._bindDatePickers();
  }

  private _bindDatePickers(): void {
    this._bindDatePickerPair('receivedDate', 'receivedDatePicker');
    this._bindDatePickerPair('dateComplete', 'dateCompletePicker');
  }

  private _bindDatePickerPair(textId: string, pickerId: string): void {
    const text = this._byId(textId) as HTMLInputElement | null;
    const picker = this._byId(pickerId) as HTMLInputElement | null;
    const wrap = this._byId(`${textId}Wrap`);
    if (!text || !picker || !wrap) {
      return;
    }

    const openPicker = (): void => {
      const anyPicker = picker as unknown as { showPicker?: () => void };
      if (typeof anyPicker.showPicker === 'function') {
        anyPicker.showPicker();
      } else {
        picker.click();
      }
    };

    text.addEventListener('click', openPicker);
    wrap.addEventListener('click', openPicker);

    const syncFromPicker = (): void => {
      const iso = (picker.value || '').trim();
      text.value = this._isoToMmDdYyyy(iso);
    };
    picker.addEventListener('input', syncFromPicker);
    picker.addEventListener('change', syncFromPicker);

    const syncToPicker = (): void => {
      const iso = this._parseMmDdYyyyToIso(text.value);
      if (iso) {
        picker.value = iso;
        text.value = this._isoToMmDdYyyy(iso);
      }
    };
    text.addEventListener('blur', syncToPicker);
    text.addEventListener('change', syncToPicker);
  }

  private _handleCreateClick(): void {
    this._createItem().catch(error => {
      this._showMessage(`Save failed: ${this._formatError(error)}`, 'danger');
    });
  }

  private _handleUpdateClick(): void {
    this._updateItem(this._getItemId()).catch(error => {
      this._showMessage(`Update failed: ${this._formatError(error)}`, 'danger');
    });
  }

  private _openAttachmentModal(): void {
    const backdrop = this._byId('attModalBackdrop');
    if (!backdrop) return;
    this._attModalFile = null;
    this._setValue('attName', '');
    this._setValue('attDesc', '');
    this._setValue('attProject', this._value('pricingNumber'));
    const docType = this._byId('attDocType') as HTMLSelectElement | null;
    if (docType) docType.value = '';

    this._setAttachmentModalEnabled(false);
    this._setAttachmentOkEnabled(false);
    backdrop.classList.remove(styles.hidden);
    backdrop.setAttribute('aria-hidden', 'false');
  }

  private _closeAttachmentModal(): void {
    const backdrop = this._byId('attModalBackdrop');
    if (!backdrop) return;
    backdrop.classList.add(styles.hidden);
    backdrop.setAttribute('aria-hidden', 'true');
  }

  private _setAttachmentModalEnabled(enabled: boolean): void {
    const name = this._byId('attName') as HTMLInputElement | null;
    const desc = this._byId('attDesc') as HTMLInputElement | null;
    const doc = this._byId('attDocType') as HTMLSelectElement | null;
    if (name) name.disabled = !enabled;
    if (desc) desc.disabled = !enabled;
    if (doc) doc.disabled = !enabled;
  }

  private _setAttachmentOkEnabled(enabled: boolean): void {
    const ok = this._byId('attBtnOk') as HTMLButtonElement | null;
    if (ok) ok.disabled = !enabled;
  }

  private _handleAttachmentUploadClicked(): void {
    const fileInput = this._byId('attFile') as HTMLInputElement | null;
    const f = fileInput?.files?.[0] || null;
    if (!f) {
      this._showMessage('Select a file.', 'danger');
      return;
    }
    this._attModalFile = f;
    this._setValue('attName', f.name);
    this._setAttachmentModalEnabled(true);
    this._validateAttachmentModal();
  }

  private _bindAttachmentModalValidation(): void {
    const name = this._byId('attName') as HTMLInputElement | null;
    const desc = this._byId('attDesc') as HTMLInputElement | null;
    const doc = this._byId('attDocType') as HTMLSelectElement | null;
    [name, desc].forEach(inp => inp?.addEventListener('input', () => this._validateAttachmentModal()));
    doc?.addEventListener('change', () => this._validateAttachmentModal());
  }

  private _validateAttachmentModal(): void {
    const name = this._value('attName').trim();
    const doc = (this._byId('attDocType') as HTMLSelectElement | null)?.value?.trim() || '';
    const proj = this._value('attProject').trim();
    const ok = !!this._attModalFile && !!name && !!doc && !!proj;
    this._setAttachmentOkEnabled(ok);
  }

  private _handleAttachmentOk(): void {
    this._validateAttachmentModal();
    const okBtn = this._byId('attBtnOk') as HTMLButtonElement | null;
    if (okBtn?.disabled) return;
    this._uploadDocumentFromModal().catch(error => {
      this._showMessage(`Document upload failed: ${this._formatError(error)}`, 'danger');
    });
  }

  private async _uploadDocumentFromModal(): Promise<void> {
    const file = this._attModalFile;
    const pricingKey = this._value('pricingNumber').trim();
    if (!file || !pricingKey) {
      this._showMessage('Select a file after the pricing item has been saved.', 'danger');
      return;
    }

    const docType = (this._byId('attDocType') as HTMLSelectElement | null)?.value || '';
    const desc = this._value('attDesc');
    if (!docType.trim()) {
      this._showMessage('Doc Type is required.', 'danger');
      return;
    }

    const uploadBtn = this._byId('attBtnOk') as HTMLButtonElement | null;
    if (uploadBtn) uploadBtn.disabled = true;
    try {
      const rootInfo = (await this._qdrSp.web.lists
        .getByTitle(this.properties.documentsLibraryTitle)
        .select('RootFolder/ServerRelativeUrl')
        .expand('RootFolder')()) as { RootFolder?: { ServerRelativeUrl?: string } };

      const folder = rootInfo.RootFolder?.ServerRelativeUrl || '';
      if (!folder) {
        throw new Error('Document library root folder could not be resolved.');
      }

      const uploadUrl = `${QDRV4_MODELS_WEB_URL}/_api/web/GetFolderByServerRelativePath(decodedurl='${encodeURIComponent(
        folder
      )}')/Files/addUsingPath(decodedurl='${encodeURIComponent(file.name)}',overwrite=true)`;

      const uploadResponse = await this._postWithODataFallback(uploadUrl, file);

      if (!uploadResponse.ok) {
        throw new Error(`Upload failed with ${uploadResponse.status}.`);
      }

      const uploadJson = (await uploadResponse.json()) as { ListItemAllFields?: { Id?: number } };
      const itemId = uploadJson.ListItemAllFields?.Id;
      if (!itemId) {
        throw new Error('Uploaded file metadata item was not returned.');
      }

      const docFields = await this._getDocumentFieldMetaMap();
      const projectInternal = this._resolveInternalName(docFields, DOC_PROJECT_FIELD_CANDIDATES) || 'Project_x0020__x0023_';
      const payload: Record<string, unknown> = {
        Description0: desc,
        DocType: docType,
        [projectInternal]: pricingKey
      };

      await this._qdrSp.web.lists.getByTitle(this.properties.documentsLibraryTitle).items.getById(itemId).update(payload);

      this._closeAttachmentModal();
      await this._loadDocuments();
      this._showMessage('Document uploaded successfully.', 'success');
    } finally {
      if (uploadBtn) uploadBtn.disabled = false;
    }
  }

  private async _postWithODataFallback(url: string, body: BodyInit): Promise<import('@microsoft/sp-http').SPHttpClientResponse> {
    // First try without custom Accept header.
    try {
      const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, { body });
      if (res.ok || res.status !== 406) {
        return res;
      }
    } catch {
      // continue to explicit Accept fallback
    }

    const acceptHeaders = [
      'application/json;odata=nometadata',
      'application/json;odata=minimalmetadata',
      'application/json;odata=verbose'
    ];
    let last: import('@microsoft/sp-http').SPHttpClientResponse | undefined;
    for (let i = 0; i < acceptHeaders.length; i++) {
      const accept = acceptHeaders[i];
      try {
        const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
          headers: { Accept: accept },
          body
        });
        last = res;
        if (res.ok || res.status !== 406) {
          return res;
        }
      } catch {
        // try next Accept
      }
    }
    // If all attempts failed, return last response if present, otherwise throw.
    if (last) return last;
    throw new Error('Upload failed (no response).');
  }

  private async _hydrateStatusOptions(): Promise<void> {
    const items = (await this._qdrSp.web.lists
      .getByTitle(this.properties.statusListTitle)
      .items.select('StatusValue', 'Title')
      .filter(`Title eq 'Pricing'`)()) as Array<{ StatusValue?: string }>;

    const values = items
      .map(item => (item.StatusValue || '').trim())
      .filter(Boolean);

    this._setSelectOptions('status', values, 'Select status');
  }

  private async _hydrateModelSource(): Promise<void> {
    await this._loadBrandValuesFromModelsList();
  }

  private _applyDefaultPeople(): void {
    if (this._mode !== 'new') {
      return;
    }
    // Keep Submitted by and Owner empty on new forms (per legacy requirement).
  }

  private _setDefaultStatus(): void {
    const statusSelect = this._byId('status') as HTMLSelectElement | null;
    if (!statusSelect) {
      return;
    }

    const preferred = ['Not Started', 'Submitted', 'Open'];
    for (let i = 0; i < preferred.length; i++) {
      const option = this._findOptionByValue(statusSelect, preferred[i]);
      if (option) {
        statusSelect.value = option.value;
        return;
      }
    }

    if (statusSelect.options.length > 1) {
      statusSelect.selectedIndex = 1;
    }
  }

  private async _loadExistingItem(): Promise<void> {
    const itemId = this._getItemId();
    if (!itemId) {
      throw new Error('Missing item ID.');
    }

    const fieldMap = await this._getFieldMetaMap();
    const selectFields: string[] = ['Id'];
    const expandFields: string[] = [];

    Object.keys(FIELD_CANDIDATES).forEach(key => {
      const internal = this._resolveInternalName(fieldMap, FIELD_CANDIDATES[key]);
      if (!internal) {
        return;
      }

      const meta = fieldMap[internal];
      if (meta?.typeAsString === 'User' || meta?.typeAsString === 'UserMulti') {
        selectFields.push(`${internal}/Title`);
        expandFields.push(internal);
      } else {
        selectFields.push(internal);
      }
    });

    const item = await this._qdrSp.web.lists
      .getByTitle(this.properties.requestListTitle)
      .items.getById(itemId)
      .select(...this._unique(selectFields))
      .expand(...this._unique(expandFields))();

    this._setValue('pricingNumber', this._valueFromItem(item, fieldMap, 'pricing'));
    this._setDateValue('receivedDate', this._valueFromItem(item, fieldMap, 'receivedDate'));
    this._setValue('status', this._valueFromItem(item, fieldMap, 'status'));
    const submittedByTitle = this._userValueFromItem(item, fieldMap, 'submittedBy');
    if (submittedByTitle) {
      this._setPersonResolved('submittedBy', submittedByTitle, submittedByTitle);
    } else {
      this._clearPersonResolved('submittedBy', false);
    }
    const ownerTitle = this._userValueFromItem(item, fieldMap, 'owner');
    if (ownerTitle) {
      this._setPersonResolved('owner', ownerTitle, ownerTitle);
    } else {
      this._clearPersonResolved('owner', false);
    }
    this._setDateValue('dateComplete', this._valueFromItem(item, fieldMap, 'dateComplete'));
    const brand = this._valueFromItem(item, fieldMap, 'brand');
    this._setValue('brand', brand);
    await this._loadModelTypesFromModelsList(brand);
    const mt = this._multiValueFromItem(item, fieldMap, 'modelType');
    this._setSelectValues('modelType', mt);
    await this._loadModelsFromModelsList(mt);
    this._setSelectValues('model', this._multiValueFromItem(item, fieldMap, 'model'));
    this._setRadioValue('aq', this._normalizeYesNo(this._rawItemValue(item, fieldMap, 'aq')));
    this._setRadioValue('catalog', this._normalizeYesNo(this._rawItemValue(item, fieldMap, 'catalog')));
    this._setRadioValue('configurator', this._normalizeYesNo(this._rawItemValue(item, fieldMap, 'configurator')));
    this._setRadioValue('masterList', this._normalizeYesNo(this._rawItemValue(item, fieldMap, 'masterList')));
    this._setRadioValue('priceList', this._normalizeYesNo(this._rawItemValue(item, fieldMap, 'priceList')));
    this._setValue('description', this._valueFromItem(item, fieldMap, 'description'));

    const notes = this._valueFromItem(item, fieldMap, 'notes');
    if (this._mode === 'edit') {
      this._setValue('notesHistory', notes);
      this._setValue('notesInput', '');
    } else {
      this._setValue('notesInput', notes);
    }
  }

  private async _createItem(): Promise<void> {
    const saveButton = this._byId('btnSave') as HTMLButtonElement | null;
    if (saveButton) {
      saveButton.disabled = true;
    }

    try {
      const payload = await this._buildPayload(true);
      if (!payload) {
        return;
      }

      const result = await this._qdrSp.web.lists.getByTitle(this.properties.requestListTitle).items.add(payload);
      const newId = this._extractItemId(result);
      this._showMessage('Form submitted successfully.', 'success');

      if (newId) {
        this._navigate('display', newId);
      }
    } catch (error) {
      this._showMessage(`Save failed: ${this._formatError(error)}`, 'danger');
    } finally {
      if (saveButton) {
        saveButton.disabled = false;
      }
    }
  }

  private async _updateItem(itemId?: number): Promise<void> {
    if (!itemId) {
      this._showMessage('Missing item ID for update.', 'danger');
      return;
    }

    const updateButton = this._byId('btnUpdate') as HTMLButtonElement | null;
    if (updateButton) {
      updateButton.disabled = true;
    }

    try {
      const payload = await this._buildPayload(false);
      if (!payload) {
        return;
      }

      await this._qdrSp.web.lists.getByTitle(this.properties.requestListTitle).items.getById(itemId).update(payload);
      this._showMessage('Form updated successfully.', 'success');
      this._navigate('display', itemId);
    } catch (error) {
      this._showMessage(`Update failed: ${this._formatError(error)}`, 'danger');
    } finally {
      if (updateButton) {
        updateButton.disabled = false;
      }
    }
  }

  private async _buildPayload(isNew: boolean): Promise<Record<string, unknown> | null> {
    const errors = this._validateForm();
    if (errors.length) {
      this._showValidation(errors);
      return null;
    }

    this._showValidation([]);

    const fieldMap = await this._getFieldMetaMap();
    const payload: Record<string, unknown> = {};
    const pricingValue = isNew ? await this._reservePricingNumber() : this._value('pricingNumber');
    const notesValue = this._composeNotes();

    this._setPayloadValue(payload, fieldMap, 'pricing', pricingValue);
    this._setPayloadValue(payload, fieldMap, 'title', pricingValue);
    this._setPayloadValue(payload, fieldMap, 'receivedDate', this._toIsoDate(this._value('receivedDate')));
    this._setPayloadValue(payload, fieldMap, 'status', this._value('status'));
    this._setPayloadValue(payload, fieldMap, 'dateComplete', this._toIsoDate(this._value('dateComplete')));
    this._setPayloadValue(payload, fieldMap, 'brand', this._value('brand'));
    this._setPayloadValue(payload, fieldMap, 'modelType', this._selectedValues('modelType'));
    this._setPayloadValue(payload, fieldMap, 'model', this._selectedValues('model'));
    this._setPayloadValue(payload, fieldMap, 'aq', this._radioValue('aq'));
    this._setPayloadValue(payload, fieldMap, 'catalog', this._radioValue('catalog'));
    this._setPayloadValue(payload, fieldMap, 'configurator', this._radioValue('configurator'));
    this._setPayloadValue(payload, fieldMap, 'masterList', this._radioValue('masterList'));
    this._setPayloadValue(payload, fieldMap, 'priceList', this._radioValue('priceList'));
    this._setPayloadValue(payload, fieldMap, 'description', this._value('description'));
    this._setPayloadValue(payload, fieldMap, 'notes', notesValue);

    const submittedById = await this._ensureUserId(this._getPersonPayloadString('submittedBy'));
    const ownerId = await this._ensureUserId(this._getPersonPayloadString('owner'));

    if (!submittedById || !ownerId) {
      this._showValidation(['Submitted by and Owner must resolve to valid SharePoint users.']);
      return null;
    }

    this._setUserPayload(payload, fieldMap, 'submittedBy', submittedById);
    this._setUserPayload(payload, fieldMap, 'owner', ownerId);

    this._setValue('pricingNumber', pricingValue);
    return payload;
  }

  private _validateForm(): string[] {
    const errors: string[] = [];

    if (!this._value('receivedDate')) errors.push('Received Date is required.');
    const submittedByText = this._getPersonPayloadString('submittedBy');
    const ownerText = this._getPersonPayloadString('owner');
    const submittedByMulti = this._hasMultiplePeopleTokens(submittedByText);
    const ownerMulti = this._hasMultiplePeopleTokens(ownerText);

    if (submittedByMulti) {
      errors.push('Submitted by allows only one name.');
      this._setPersonValidation('submittedBy', 'You can only enter one name.');
    } else if (!submittedByText) {
      errors.push('Submitted by is required.');
      this._setPersonValidation('submittedBy', 'Submitted by is required.');
    } else {
      this._setPersonValidation('submittedBy', '');
    }

    if (ownerMulti) {
      errors.push('Owner allows only one name.');
      this._setPersonValidation('owner', 'You can only enter one name.');
    } else if (!ownerText) {
      errors.push('Owner is required.');
      this._setPersonValidation('owner', 'Owner is required.');
    } else {
      this._setPersonValidation('owner', '');
    }
    if (!this._value('brand')) errors.push('Brand is required.');
    if (!this._selectedValues('modelType').length) errors.push('Model Type is required.');
    if (!this._selectedValues('model').length) errors.push('Model is required.');
    if (!this._value('status')) errors.push('Status is required.');
    if (!this._value('description')) errors.push('Description is required.');

    if (this._value('status') === 'Complete') {
      if (!this._value('dateComplete')) {
        errors.push('Date Complete is required when Status is Complete.');
      }

      ['aq', 'catalog', 'configurator', 'masterList', 'priceList'].forEach(name => {
        if (!this._radioValue(name)) {
          errors.push('All Areas affected values must be selected when Status is Complete.');
        }
      });
    }

    return this._unique(errors);
  }

  private _composeNotes(): string {
    const existing = this._value('notesHistory');
    const current = this._value('notesInput').trim();
    if (!current) {
      return this._mode === 'edit' ? existing : this._value('notesInput');
    }

    const stamp = `${this._formatPacificNow()} - ${this.context.pageContext.user.displayName} - \n${current};`;
    return this._mode === 'edit' && existing ? `${stamp}\n${existing}` : stamp;
  }

  private async _reservePricingNumber(): Promise<string> {
    const items = (await this._qdrSp.web.lists
      .getByTitle(this.properties.numberingListTitle)
      .items.select('Id', 'Title', 'LastNoUsed', 'Prefix', 'LeadingZeros')
      .filter(`Title eq 'Pricing'`)
      .top(1)()) as Array<{ Id: number; LastNoUsed?: number; Prefix?: string; LeadingZeros?: string }>;

    if (!items.length) {
      throw new Error('SequentialNumbering item for Pricing was not found.');
    }

    const item = items[0];
    const next = Number(item.LastNoUsed || 0) + 1;
    const zeroLength = (item.LeadingZeros || '').length;
    const padded = zeroLength > 0 ? this._leftPad(String(next), zeroLength, '0') : String(next);
    const value = `${item.Prefix || ''}${padded} - PR`;

    await this._qdrSp.web.lists.getByTitle(this.properties.numberingListTitle).items.getById(item.Id).update({
      LastNoUsed: next
    });

    return value;
  }

  private async _loadDocuments(): Promise<void> {
    const pricingKey = this._value('pricingNumber').trim();
    const body = this._byId('documentsBody');
    if (!body) {
      return;
    }

    if (!pricingKey) {
      body.innerHTML = '<tr><td colspan="5">Save the item to load documents.</td></tr>';
      return;
    }

    const filterValue = pricingKey.replace(/'/g, "''");
    const listTitle = (this.properties.documentsLibraryTitle || '').trim();
    const safeListTitle = listTitle.replace(/'/g, "''");
    const url =
      `${QDRV4_MODELS_WEB_URL}/_api/web/lists/getByTitle('${safeListTitle}')/items` +
      `?$select=EncodedAbsUrl,FileLeafRef,DocType,Project_x0020__x0023_,Description0,Created,Author/Title` +
      `&$expand=Author` +
      `&$top=5000` +
      `&$filter=Project_x0020__x0023_ eq '${filterValue}'`;

    const out = await this._getJsonWithODataFallback(url);
    if (!out.ok || !out.json) {
      throw new Error(`Document query failed with ${out.status}.`);
    }
    const json = out.json as { value?: IPricingDocument[]; d?: { results?: IPricingDocument[] } };
    const items = Array.isArray((json as { value?: IPricingDocument[] }).value)
      ? (json as { value?: IPricingDocument[] }).value || []
      : (json.d?.results || []);

    if (!items.length) {
      body.innerHTML = '<tr><td colspan="5">No documents found.</td></tr>';
      return;
    }

    body.innerHTML = items
      .map(item => {
        const link = item.EncodedAbsUrl
          ? `<a href="${item.EncodedAbsUrl}" target="_blank" rel="noreferrer">${this._escapeHtml(item.FileLeafRef || 'Open')}</a>`
          : this._escapeHtml(item.FileLeafRef || '');

        return `
          <tr>
            <td>${link}</td>
            <td>${this._escapeHtml(item.DocType || '')}</td>
            <td>${this._escapeHtml(item.Description0 || '')}</td>
            <td>${this._escapeHtml(this._formatDateTime(item.Created))}</td>
            <td>${this._escapeHtml(item.Author?.Title || '')}</td>
          </tr>
        `;
      })
      .join('');
  }

  private async _getJsonWithODataFallback(url: string): Promise<{ ok: boolean; status: number; json?: unknown }> {
    // First try without custom Accept header.
    try {
      const res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (res.ok) {
        const json = (await res.json()) as unknown;
        return { ok: true, status: res.status, json };
      }
      if (res.status !== 406) {
        return { ok: false, status: res.status };
      }
    } catch {
      // continue to explicit Accept fallback
    }

    const acceptHeaders = [
      'application/json;odata=nometadata',
      'application/json;odata=minimalmetadata',
      'application/json;odata=verbose'
    ];
    let lastStatus = 0;
    for (let i = 0; i < acceptHeaders.length; i++) {
      const accept = acceptHeaders[i];
      try {
        const res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
          headers: { Accept: accept }
        });
        lastStatus = res.status;
        if (res.ok) {
          const json = (await res.json()) as unknown;
          return { ok: true, status: res.status, json };
        }
        if (res.status !== 406) {
          return { ok: false, status: res.status };
        }
      } catch {
        // try next Accept
      }
    }
    return { ok: false, status: lastStatus || 406 };
  }

  // (legacy inline upload removed; attachments use the modal flow)

  private _onBrandChanged(): void {
    const brand = this._value('brand');
    this._setSelectOptions('modelType', [], '');
    this._setSelectOptions('model', [], '');
    this._setValue('modelType', '');
    this._setValue('model', '');
    this._refreshSelect2('modelType');
    this._refreshSelect2('model');
    this._loadModelTypesFromModelsList(brand)
      .then(() => this._refreshSelect2('modelType'))
      .catch(() => undefined);
  }

  private _applySelect2(): void {
    this._setupSelect2For('status', false, 'Select status');
    this._setupSelect2For('brand', false, 'Select brand');
    this._setupSelect2For('modelType', true, '');
    this._setupSelect2For('model', true, '');
    this._select2Ready = true;
  }

  private _setupSelect2For(id: string, multiple: boolean, placeholder: string): void {
    const selectEl = this._byId(id) as HTMLSelectElement | null;
    if (!selectEl) {
      return;
    }

    const jq = $(selectEl) as unknown as ISelect2JQuery;
    const hasSelect2 = typeof jq.data('select2') !== 'undefined';
    if (hasSelect2) {
      jq.select2('destroy');
    }

    jq.select2({
      width: '100%',
      placeholder,
      multiple,
      // Match QDR behavior: close after each selection (even for multi-selects).
      closeOnSelect: true
    });

    // Ensure Select2 interactions fire our native change listeners.
    // (Some builds only trigger jQuery events, which would bypass addEventListener('change', ...).)
    const fireNativeChange = (): void => {
      try {
        selectEl.dispatchEvent(new Event('change', { bubbles: true }));
      } catch {
        // ignore
      }
    };
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    (jq as unknown as any).on?.('select2:select', () => {
      fireNativeChange();
      try {
        // Some builds require closing on the element, not the cached wrapper.
        ($(selectEl) as unknown as ISelect2JQuery).select2('close');
      } catch {
        // ignore
      }
    });
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    (jq as unknown as any).on?.('select2:unselect', fireNativeChange);
  }

  private _onModelTypeChanged(): void {
    const modelTypes = this._selectedValues('modelType');
    this._setSelectOptions('model', [], '');
    this._setValue('model', '');
    this._refreshSelect2('model');
    this._loadModelsFromModelsList(modelTypes)
      .then(() => this._refreshSelect2('model'))
      .catch(() => undefined);
  }

  private _syncStatusUi(): void {
    const required = this._value('status') === 'Complete';
    ['dateCompleteRequired', 'aqRequired', 'catalogRequired', 'configuratorRequired', 'masterListRequired', 'priceListRequired']
      .forEach(id => this._byId(id)?.classList.toggle(styles.hidden, !required));
  }

  private async _getFieldMetaMap(): Promise<Record<string, IFieldMeta>> {
    if (!this._fieldMetaPromise) {
      this._fieldMetaPromise = this._loadFieldMap(this._qdrSp, this.properties.requestListTitle);
    }
    return this._fieldMetaPromise;
  }

  private async _getDocumentFieldMetaMap(): Promise<Record<string, IFieldMeta>> {
    if (!this._docFieldMetaPromise) {
      this._docFieldMetaPromise = this._loadFieldMap(this._qdrSp, this.properties.documentsLibraryTitle);
    }
    return this._docFieldMetaPromise;
  }

  private async _getModelsFieldMetaMap(): Promise<Record<string, IFieldMeta>> {
    if (!this._modelsFieldMetaPromise) {
      // Models list lives in QDRv4 site.
      this._modelsFieldMetaPromise = this._loadFieldMap(this._modelsSp, this.properties.modelsListTitle || 'Models');
    }
    return this._modelsFieldMetaPromise;
  }

  private _escapeODataStringLiteral(value: string): string {
    return (value || '').replace(/'/g, "''");
  }

  private async _ensureModelsInternals(): Promise<{ brandInternal: string; modelTypeInternal: string; modelInternal: string }> {
    if (this._modelsInternals) {
      return this._modelsInternals;
    }
    const map = await this._getModelsFieldMetaMap();
    const brandInternal = this._resolveInternalName(map, MODELS_FIELD_CANDIDATES.brand) || 'Title';
    const modelTypeInternal =
      this._resolveInternalName(map, [...MODELS_FIELD_CANDIDATES.modelType, 'ModelType0']) || 'ModelType';
    const modelInternal =
      this._resolveInternalName(map, ['Model(s)', ...MODELS_FIELD_CANDIDATES.model, 'Model0']) || 'Model';
    this._modelsInternals = { brandInternal, modelTypeInternal, modelInternal };
    return this._modelsInternals;
  }

  private async _loadBrandValuesFromModelsList(): Promise<void> {
    const { brandInternal } = await this._ensureModelsInternals();
    const items = (await this._modelsSp.web.lists
      .getByTitle('Models')
      .items.select(brandInternal)
      .top(4999)()) as Array<Record<string, unknown>>;
    const brands = this._unique(items.map(i => String(i[brandInternal] || '').trim()));
    this._setSelectOptions('brand', brands, 'Select brand');
    this._setSelectOptions('modelType', [], '');
    this._setSelectOptions('model', [], '');
  }

  private async _loadModelTypesFromModelsList(brand: string): Promise<void> {
    const b = (brand || '').trim();
    this._setSelectOptions('modelType', [], '');
    this._setSelectOptions('model', [], '');
    if (!b) return;
    const { brandInternal, modelTypeInternal } = await this._ensureModelsInternals();
    const items = (await this._modelsSp.web.lists
      .getByTitle('Models')
      .items.select(modelTypeInternal)
      .filter(`${brandInternal} eq '${this._escapeODataStringLiteral(b)}'`)
      .top(4999)()) as Array<Record<string, unknown>>;
    const modelTypes = this._unique(items.map(i => String(i[modelTypeInternal] || '').trim()));
    this._setSelectOptions('modelType', modelTypes, '');
  }

  private async _loadModelsFromModelsList(modelTypes: string[]): Promise<void> {
    this._setSelectOptions('model', [], '');
    const selectedTypes = (modelTypes || []).map(s => (s || '').trim()).filter(Boolean);
    if (!selectedTypes.length) return;
    const brand = this._value('brand');
    const { brandInternal, modelTypeInternal, modelInternal } = await this._ensureModelsInternals();
    const all: string[] = [];
    for (let i = 0; i < selectedTypes.length; i++) {
      const mt = selectedTypes[i];
      const parts: string[] = [];
      if (brand) {
        parts.push(`${brandInternal} eq '${this._escapeODataStringLiteral(brand)}'`);
      }
      parts.push(`${modelTypeInternal} eq '${this._escapeODataStringLiteral(mt)}'`);
      const filter = parts.join(' and ');
      const items = (await this._modelsSp.web.lists
        .getByTitle('Models')
        .items.select(modelInternal)
        .filter(filter)
        .top(4999)()) as Array<Record<string, unknown>>;
      for (let j = 0; j < items.length; j++) {
        const m = String(items[j]?.[modelInternal] || '').trim();
        if (m) all.push(m);
      }

      if (brand && items.length === 0) {
        const fallbackItems = (await this._modelsSp.web.lists
          .getByTitle('Models')
          .items.select(modelInternal)
          .filter(`${modelTypeInternal} eq '${this._escapeODataStringLiteral(mt)}'`)
          .top(4999)()) as Array<Record<string, unknown>>;
        for (let k = 0; k < fallbackItems.length; k++) {
          const m2 = String(fallbackItems[k]?.[modelInternal] || '').trim();
          if (m2) all.push(m2);
        }
      }
    }
    const models = this._unique(all);
    this._setSelectOptions('model', models, '');
  }

  private async _loadFieldMap(sp: SPFI, listTitle: string): Promise<Record<string, IFieldMeta>> {
    const fields = (await sp.web.lists
      .getByTitle(listTitle)
      .fields.select('Title', 'InternalName', 'TypeAsString', 'AllowMultipleValues')()) as Array<{
      Title?: string;
      InternalName?: string;
      TypeAsString?: string;
      AllowMultipleValues?: boolean;
    }>;

    const map: Record<string, IFieldMeta> = {};
    fields.forEach(field => {
      if (!field.InternalName) {
        return;
      }

      const meta: IFieldMeta = {
        title: field.Title || field.InternalName,
        internalName: field.InternalName,
        typeAsString: field.TypeAsString,
        allowMultipleValues: field.AllowMultipleValues
      };

      map[field.InternalName] = meta;
      map[meta.title] = meta;
    });

    return map;
  }

  private _resolveInternalName(fieldMap: Record<string, IFieldMeta>, candidates: string[]): string | undefined {
    for (let i = 0; i < candidates.length; i++) {
      const meta = fieldMap[candidates[i]];
      if (meta?.internalName) {
        return meta.internalName;
      }
    }

    return undefined;
  }

  private _rawItemValue(item: Record<string, unknown>, fieldMap: Record<string, IFieldMeta>, key: string): unknown {
    const internal = this._resolveInternalName(fieldMap, FIELD_CANDIDATES[key]);
    return internal ? item[internal] : undefined;
  }

  private _valueFromItem(item: Record<string, unknown>, fieldMap: Record<string, IFieldMeta>, key: string): string {
    const value = this._rawItemValue(item, fieldMap, key);
    if (typeof value === 'string') {
      return value;
    }
    if (typeof value === 'number') {
      return String(value);
    }
    if (value && typeof value === 'object' && 'results' in (value as Record<string, unknown>)) {
      return ((value as { results?: string[] }).results || []).join(', ');
    }
    return '';
  }

  private _userValueFromItem(item: Record<string, unknown>, fieldMap: Record<string, IFieldMeta>, key: string): string {
    const value = this._rawItemValue(item, fieldMap, key);
    if (!value || typeof value !== 'object') {
      return '';
    }

    if ('Title' in value) {
      return ((value as { Title?: string }).Title || '').trim();
    }

    if ('results' in value) {
      const results = (value as { results?: Array<{ Title?: string }> }).results || [];
      return results.map(entry => entry.Title || '').filter(Boolean).join(', ');
    }

    return '';
  }

  private _multiValueFromItem(item: Record<string, unknown>, fieldMap: Record<string, IFieldMeta>, key: string): string[] {
    const value = this._rawItemValue(item, fieldMap, key);
    if (Array.isArray(value)) {
      return value.filter((entry): entry is string => typeof entry === 'string');
    }
    if (value && typeof value === 'object' && 'results' in (value as Record<string, unknown>)) {
      return ((value as { results?: string[] }).results || []).filter(Boolean);
    }
    if (typeof value === 'string') {
      return value.split(',').map(entry => entry.trim()).filter(Boolean);
    }
    return [];
  }

  private _setPayloadValue(
    payload: Record<string, unknown>,
    fieldMap: Record<string, IFieldMeta>,
    key: string,
    value: string | string[] | undefined
  ): void {
    const internal = this._resolveInternalName(fieldMap, FIELD_CANDIDATES[key]);
    if (!internal || typeof value === 'undefined') {
      return;
    }

    const meta = fieldMap[internal];
    if (!meta) {
      return;
    }

    if (Array.isArray(value)) {
      if (meta.typeAsString === 'MultiChoice') {
        payload[internal] = { results: value };
      } else {
        payload[internal] = value.join(', ');
      }
      return;
    }

    if (meta.typeAsString === 'Boolean') {
      if (!value) {
        return;
      }
      payload[internal] = value === 'Yes' || value === 'true';
      return;
    }

    payload[internal] = value;
  }

  private _setUserPayload(
    payload: Record<string, unknown>,
    fieldMap: Record<string, IFieldMeta>,
    key: string,
    userId: number
  ): void {
    const internal = this._resolveInternalName(fieldMap, FIELD_CANDIDATES[key]);
    if (!internal) {
      return;
    }

    const meta = fieldMap[internal];
    if (!meta) {
      return;
    }

    if (meta.allowMultipleValues) {
      payload[`${internal}Id`] = { results: [userId] };
    } else {
      payload[`${internal}Id`] = userId;
    }
  }

  private async _ensureUserId(token: string): Promise<number | undefined> {
    const trimmed = token.trim();
    if (!trimmed) {
      return undefined;
    }

    const ensured = (await this._qdrSp.web.ensureUser(trimmed)) as { Id?: number };
    return ensured.Id;
  }

  /** Value sent on save: resolved chip identity/name, or typed text in the box. */
  private _getPersonPayloadString(key: PersonPickerKey): string {
    const chip = this._personChips[key];
    if (chip?.identity?.trim()) {
      return chip.identity.trim();
    }
    if (chip?.displayName?.trim()) {
      return chip.displayName.trim();
    }
    const inp = this._byId(key) as HTMLInputElement | null;
    return (inp?.value || '').trim();
  }

  private _splitPeopleTokens(value: string): string[] {
    const raw = (value || '').trim();
    if (!raw) return [];
    return raw
      .split(/[;\n,]+/g)
      .map(t => t.trim())
      .filter(Boolean);
  }

  private _hasMultiplePeopleTokens(value: string): boolean {
    const tokens = this._splitPeopleTokens(value);
    return tokens.length > 1;
  }

  private _setPersonValidation(key: PersonPickerKey, message: string): void {
    const el = this._byId(`${key}Validation`);
    if (!el) return;
    const msg = (message || '').trim();
    if (!msg) {
      el.textContent = '';
      el.classList.add(styles.hidden);
      return;
    }
    el.textContent = msg;
    el.classList.remove(styles.hidden);
  }

  private _escapeHtmlLite(s: string): string {
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  }

  private _entityLineFromPickerEntity(e: Record<string, unknown>): string {
    const ed = (e as unknown as { EntityData?: unknown }).EntityData;
    if (!ed || typeof ed !== 'object') {
      return '';
    }
    const o = ed as unknown as { Title?: unknown; JobTitle?: unknown; Department?: unknown; Email?: unknown };
    const title = typeof o.Title === 'string' ? o.Title.trim() : '';
    const job = typeof o.JobTitle === 'string' ? o.JobTitle.trim() : '';
    const dept = typeof o.Department === 'string' ? o.Department.trim() : '';
    const email = typeof o.Email === 'string' ? o.Email.trim() : '';
    const parts = [title, job, dept, email].filter(Boolean);
    return parts.join(' · ');
  }

  /** Normalize PnP / classic picker payload shapes to entity objects. */
  private _normalizePeoplePickerEntities(raw: unknown): Array<Record<string, unknown>> {
    if (!raw) {
      return [];
    }
    if (Array.isArray(raw)) {
      return raw as Array<Record<string, unknown>>;
    }
    if (typeof raw === 'object') {
      const o = raw as Record<string, unknown>;
      if (Array.isArray(o.Entities)) {
        return o.Entities as Array<Record<string, unknown>>;
      }
      if (Array.isArray(o.entities)) {
        return o.entities as Array<Record<string, unknown>>;
      }
    }
    return [];
  }

  private async _searchPeopleClientPicker(
    query: string
  ): Promise<Array<{ displayText: string; key: string; description: string }>> {
    const q = (query || '').trim();
    if (q.length < 1) {
      return [];
    }
    try {
      const raw = await this._sp.profiles.clientPeoplePickerSearchUser({
        AllowEmailAddresses: true,
        AllowMultipleEntities: true,
        AllUrlZones: false,
        MaximumEntitySuggestions: 25,
        PrincipalSource: 15,
        PrincipalType: 15,
        QueryString: q
      });
      const entities = this._normalizePeoplePickerEntities(raw);
      const out: Array<{ displayText: string; key: string; description: string }> = [];
      for (let i = 0; i < entities.length; i++) {
        const e = entities[i] as unknown as { Key?: unknown; DisplayText?: unknown };
        const key = typeof e.Key === 'string' ? e.Key : '';
        const displayText = typeof e.DisplayText === 'string' ? e.DisplayText : '';
        if (!key || !displayText) {
          continue;
        }
        out.push({
          key,
          displayText,
          description: this._entityLineFromPickerEntity(entities[i])
        });
      }
      if (out.length) {
        return out;
      }
      return await this._fallbackSearchSiteUsers(q);
    } catch {
      try {
        return await this._fallbackSearchSiteUsers(q);
      } catch {
        return [];
      }
    }
  }

  /** Fallback people search using /_api/web/siteusers (helps when picker service is empty). */
  private async _fallbackSearchSiteUsers(
    query: string
  ): Promise<Array<{ displayText: string; key: string; description: string }>> {
    const webUrl = this.context.pageContext.web.absoluteUrl;
    const q = encodeURIComponent(query.replace(/'/g, "''"));
    const url =
      `${webUrl}/_api/web/siteusers` +
      `?$select=Title,LoginName,Email` +
      `&$filter=substringof('${q}',Title) or substringof('${q}',LoginName) or substringof('${q}',Email)` +
      `&$top=25`;
    const res = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
      headers: { accept: 'application/json;odata=verbose' }
    });
    if (!res.ok) {
      return [];
    }
    const json = (await res.json()) as { d?: { results?: Array<{ Title?: string; LoginName?: string; Email?: string }> } };
    const results = json.d?.results || [];
    const out: Array<{ displayText: string; key: string; description: string }> = [];
    for (let i = 0; i < results.length; i++) {
      const r = results[i];
      const title = (r.Title || r.Email || r.LoginName || '').trim();
      const key = (r.LoginName || r.Email || title).trim();
      if (!title || !key) continue;
      const desc = (r.Email || '').trim();
      out.push({
        displayText: title,
        key,
        description: desc
      });
    }
    return out;
  }

  private _hidePersonSuggestions(key: PersonPickerKey): void {
    const list = this._byId(`${key}SuggestList`);
    if (list) {
      list.innerHTML = '';
      list.classList.add(styles.hidden);
    }
  }

  private async _searchPersonSuggestions(key: PersonPickerKey, query: string): Promise<void> {
    const list = this._byId(`${key}SuggestList`);
    if (!list) {
      return;
    }
    const results = await this._searchPeopleClientPicker(query);
    if (!results.length) {
      list.innerHTML = '';
      list.classList.add(styles.hidden);
      return;
    }
    list.innerHTML = '';
    for (let i = 0; i < results.length; i++) {
      const r = results[i];
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = this._css('peopleSuggestItem');
      btn.setAttribute('role', 'option');
      const primary = this._escapeHtmlLite(r.displayText);
      const sec = r.description ? this._escapeHtmlLite(r.description) : '';
      btn.innerHTML = sec
        ? `<div class="${this._css('peopleSuggestPrimary')}">${primary}</div><div class="${this._css('peopleSuggestSecondary')}">${sec}</div>`
        : `<div class="${this._css('peopleSuggestPrimary')}">${primary}</div>`;
      btn.addEventListener('mousedown', ev => {
        ev.preventDefault();
        this._setPersonResolved(key, r.displayText, r.key);
        this._hidePersonSuggestions(key);
      });
      list.appendChild(btn);
    }
    list.classList.remove(styles.hidden);
  }

  private _setPersonResolved(key: PersonPickerKey, displayName: string, identity: string, resolvedId?: number): void {
    const name = (displayName || '').trim();
    const id = (identity || '').trim();
    const identityKey = (id || name).trim();
    if (!name) {
      this._clearPersonResolved(key, false);
      return;
    }

    this._personChips[key] = {
      displayName: name,
      identity: identityKey || name,
      id: typeof resolvedId === 'number' && isFinite(resolvedId) ? resolvedId : undefined
    };

    const row = this._byId(`${key}ResolvedRow`);
    const chipsEl = this._byId(`${key}ResolvedChips`);
    const inp = this._byId(key) as HTMLInputElement | null;
    if (chipsEl) {
      chipsEl.innerHTML = '';
      const nameSpan = document.createElement('span');
      nameSpan.className = this._css('peopleResolvedName');
      nameSpan.textContent = name;

      const rmBtn = document.createElement('button');
      rmBtn.type = 'button';
      rmBtn.className = this._css('peopleClearBtn');
      rmBtn.title = 'Remove';
      rmBtn.setAttribute('aria-label', `Remove ${name}`);
      rmBtn.textContent = '×';
      rmBtn.addEventListener('click', ev => {
        ev.preventDefault();
        this._clearPersonResolved(key, true);
      });

      chipsEl.appendChild(nameSpan);
      chipsEl.appendChild(rmBtn);
    }
    if (row) {
      row.classList.remove(styles.hidden);
    }
    if (inp) {
      inp.value = '';
    }
  }

  private _clearPersonResolved(key: PersonPickerKey, focusInput: boolean): void {
    const inp = this._byId(key) as HTMLInputElement | null;
    const row = this._byId(`${key}ResolvedRow`);
    const chipsEl = this._byId(`${key}ResolvedChips`);

    this._personChips[key] = null;

    if (chipsEl) {
      chipsEl.innerHTML = '';
    }
    if (row) {
      row.classList.add(styles.hidden);
    }
    if (inp) {
      inp.value = '';
      if (focusInput) {
        inp.focus();
      }
    }
    this._hidePersonSuggestions(key);
  }

  private _bindPeoplePickers(): void {
    if (this._mode === 'display') {
      return;
    }
    (['submittedBy', 'owner'] as PersonPickerKey[]).forEach(key => this._bindPersonPicker(key));
  }

  private _bindPersonPicker(key: PersonPickerKey): void {
    const input = this._byId(key) as HTMLInputElement | null;
    if (!input || (input as HTMLInputElement & { __pricingPeopleBound?: boolean }).__pricingPeopleBound) {
      return;
    }
    (input as HTMLInputElement & { __pricingPeopleBound?: boolean }).__pricingPeopleBound = true;

    input.addEventListener('input', () => {
      const q = input.value.trim();
      if (this._hasMultiplePeopleTokens(q)) {
        this._setPersonValidation(key, 'You can only enter one name.');
        this._hidePersonSuggestions(key);
        return;
      }
      this._setPersonValidation(key, '');
      const existingTimer = this._personSuggestTimers[key];
      if (existingTimer) {
        window.clearTimeout(existingTimer);
      }
      if (q.length < 1) {
        this._hidePersonSuggestions(key);
        return;
      }
      this._personSuggestTimers[key] = window.setTimeout(() => {
        this._searchPersonSuggestions(key, q).catch(() => undefined);
      }, 250);
    });

    input.addEventListener('keydown', ev => {
      if (ev.key === 'Escape') {
        this._hidePersonSuggestions(key);
      }
    });

    input.addEventListener('blur', () => {
      const v = input.value.trim();
      if (this._hasMultiplePeopleTokens(v)) {
        this._setPersonValidation(key, 'You can only enter one name.');
      }
    });
  }

  private _formatPacificNow(): string {
    const now = new Date();
    const formatted = new Intl.DateTimeFormat('en-US', {
      timeZone: 'America/Los_Angeles',
      year: 'numeric',
      month: 'numeric',
      day: 'numeric',
      hour: 'numeric',
      minute: '2-digit',
      second: '2-digit'
    }).format(now);
    return formatted.replace(',', '');
  }

  private _formatDateTime(value?: string): string {
    if (!value) {
      return '';
    }
    const date = new Date(value);
    return isNaN(date.getTime()) ? value : date.toLocaleString();
  }

  private _normalizeYesNo(value: unknown): string {
    if (typeof value === 'boolean') {
      return value ? 'Yes' : 'No';
    }
    const text = String(value || '').trim().toLowerCase();
    if (!text) return '';
    if (text === 'true' || text === 'yes') return 'Yes';
    if (text === 'false' || text === 'no') return 'No';
    return '';
  }

  private _showValidation(errors: string[]): void {
    const container = this._byId('requiredFields');
    if (!container) {
      return;
    }

    if (!errors.length) {
      container.innerHTML = '';
      container.classList.remove(styles.visible);
      return;
    }

    container.innerHTML = `<ul>${errors.map(error => `<li>${this._escapeHtml(error)}</li>`).join('')}</ul>`;
    container.classList.add(styles.visible);
  }

  private _showMessage(message: string, kind: 'success' | 'danger' | 'info'): void {
    const container = this._byId('message');
    if (!container) {
      return;
    }

    if (!message) {
      container.textContent = '';
      container.className = styles.message;
      return;
    }

    container.textContent = message;
    container.className = `${styles.message} ${styles[kind]}`;
  }

  private _setLoading(loading: boolean): void {
    this.domElement.classList.toggle(styles.loading, loading);
  }

  private _getMode(): FormMode {
    const qs = new URLSearchParams(window.location.search);
    const explicit = qs.get('pricingMode');
    if (explicit === 'new' || explicit === 'edit' || explicit === 'display') {
      return explicit;
    }

    const id = this._getItemId();
    if (!id) {
      return 'new';
    }

    const mode = (qs.get('Mode') || '').toLowerCase();
    if (mode === 'edit') return 'edit';
    if (mode === 'view' || mode === 'display') return 'display';

    const pageType = Number(qs.get('PageType') || '');
    if (pageType === 8) return 'edit';
    if (pageType === 6) return 'display';
    return 'display';
  }

  private _getItemId(): number | undefined {
    const qs = new URLSearchParams(window.location.search);
    const path = window.location.pathname || '';
    const isSitePages = /\/SitePages\//i.test(path);
    const candidate = isSitePages ? qs.get('pricingId') || qs.get('ID') : qs.get('ID') || qs.get('pricingId');
    const value = Number(candidate || '');
    return isFinite(value) && value > 0 ? value : undefined;
  }

  private _navigate(mode: FormMode, itemId?: number): void {
    const url = new URL(window.location.href);
    url.searchParams.set('pricingMode', mode);
    if (itemId) {
      url.searchParams.set(/\/SitePages\//i.test(url.pathname) ? 'pricingId' : 'ID', String(itemId));
    }
    window.location.href = url.toString();
  }

  private _closeForm(): void {
    // Always go back to the QDRv4 Pricing dashboard (ignore web part property overrides).
    window.location.href = QDRV4_PRICING_DASHBOARD_URL;
  }

  private _goToRequestType(): void {
    // Always go to QDRv4 Create Request page (ignore web part property overrides).
    window.location.href = QDRV4_CREATE_REQUEST_URL;
  }

  private _extractItemId(result: unknown): number | undefined {
    const top = result as { Id?: number; data?: { Id?: number } };
    return top.Id || top.data?.Id;
  }

  private _formatError(error: unknown): string {
    if (error instanceof Error) {
      return error.message;
    }
    return String(error);
  }

  private _value(id: string): string {
    const el = this._byId(id) as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | null;
    if (!el) {
      return '';
    }

    if (el.tagName === 'SELECT' && (el as HTMLSelectElement).multiple) {
      return this._selectedValues(id).join(', ');
    }

    return (el.value || '').trim();
  }

  private _setValue(id: string, value: string): void {
    const el = this._byId(id) as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | null;
    if (el) {
      el.value = value || '';
    }
  }

  private _setDateValue(id: string, value: string): void {
    const iso = this._toIsoDate(value);
    this._setValue(id, this._toInputDate(value));
    this._setValue(`${id}Picker`, iso ? iso.substring(0, 10) : '');
  }

  private _setCurrentDate(id: string): void {
    this._setDateValue(id, new Date().toISOString());
  }

  private _selectedValues(id: string): string[] {
    const select = this._byId(id) as HTMLSelectElement | null;
    if (!select) {
      return [];
    }

    const values: string[] = [];
    for (let i = 0; i < select.options.length; i++) {
      const option = select.options[i];
      if (option && option.selected && option.value) {
        values.push(option.value);
      }
    }
    return values;
  }

  private _setSelectValues(id: string, values: string[]): void {
    const select = this._byId(id) as HTMLSelectElement | null;
    if (!select) {
      return;
    }

    const wanted = values.reduce<Record<string, boolean>>((acc, value) => {
      acc[value] = true;
      return acc;
    }, {});

    for (let i = 0; i < select.options.length; i++) {
      const option = select.options[i];
      if (option) {
        option.selected = !!wanted[option.value];
      }
    }
  }

  private _setSelectOptions(id: string, values: string[], placeholder: string): void {
    const select = this._byId(id) as HTMLSelectElement | null;
    if (!select) {
      return;
    }

    const current = this._selectedValues(id);
    select.innerHTML = '';

    if (!select.multiple) {
      const placeholderOption = document.createElement('option');
      placeholderOption.value = '';
      placeholderOption.text = placeholder;
      select.appendChild(placeholderOption);
    }

    values.forEach(value => {
      const option = document.createElement('option');
      option.value = value;
      option.text = value;
      select.appendChild(option);
    });

    this._setSelectValues(id, current);
    if (!select.multiple && current.length === 1) {
      select.value = current[0];
    }
    this._refreshSelect2(id);
  }

  // (removed unused helpers: _mergeSelectOptions, _clearSelect)

  private _refreshSelect2(id: string): void {
    if (!this._select2Ready || this._mode === 'display') {
      return;
    }
    const selectEl = this._byId(id) as HTMLSelectElement | null;
    if (selectEl) {
      $(selectEl).trigger('change.select2');
    }
  }

  private _radioValue(name: string): string {
    const checked = this.domElement.querySelector(`input[name="${name}"]:checked`) as HTMLInputElement | null;
    return checked?.value || '';
  }

  private _setRadioValue(name: string, value: string): void {
    const radios = this.domElement.querySelectorAll(`input[name="${name}"]`) as NodeListOf<HTMLInputElement>;
    radios.forEach(radio => {
      radio.checked = radio.value === value;
    });
  }

  private _toIsoDate(value: string): string | undefined {
    if (!value) {
      return undefined;
    }
    const parsed = this._parseMmDdYyyy(value);
    const date = parsed || new Date(value);
    return isNaN(date.getTime()) ? undefined : date.toISOString();
  }

  private _parseMmDdYyyyToIso(value: string): string | undefined {
    const parsed = this._parseMmDdYyyy(value);
    if (!parsed || isNaN(parsed.getTime())) {
      return undefined;
    }
    const month = this._leftPad(String(parsed.getMonth() + 1), 2, '0');
    const day = this._leftPad(String(parsed.getDate()), 2, '0');
    return `${parsed.getFullYear()}-${month}-${day}`;
  }

  private _toInputDate(value: string): string {
    if (!value) {
      return '';
    }
    const date = new Date(value);
    if (isNaN(date.getTime())) {
      const parsed = this._parseMmDdYyyy(value);
      return parsed ? this._formatMmDdYyyy(parsed) : '';
    }
    return this._formatMmDdYyyy(date);
  }

  private _isoToMmDdYyyy(iso?: string): string {
    const s = String(iso || '').trim();
    if (!s) {
      return '';
    }
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) {
      return '';
    }
    return `${m[2]}/${m[3]}/${m[1]}`;
  }

  private _unique(values: string[]): string[] {
    const seen: Record<string, boolean> = {};
    const output: string[] = [];
    values.forEach(value => {
      const trimmed = (value || '').trim();
      if (trimmed && !seen[trimmed]) {
        seen[trimmed] = true;
        output.push(trimmed);
      }
    });
    return output.sort((a, b) => a.localeCompare(b));
  }

  private _leftPad(value: string, length: number, fillChar: string): string {
    let output = value;
    while (output.length < length) {
      output = fillChar + output;
    }
    return output;
  }

  private _findOptionByValue(select: HTMLSelectElement, value: string): HTMLOptionElement | undefined {
    for (let i = 0; i < select.options.length; i++) {
      const option = select.options[i];
      if (option && option.value === value) {
        return option;
      }
    }
    return undefined;
  }

  private _parseMmDdYyyy(value: string): Date | undefined {
    const trimmed = (value || '').trim();
    const match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(trimmed);
    if (!match) {
      return undefined;
    }
    const month = Number(match[1]);
    const day = Number(match[2]);
    const year = Number(match[3]);
    const parsed = new Date(year, month - 1, day);
    if (
      isNaN(parsed.getTime()) ||
      parsed.getFullYear() !== year ||
      parsed.getMonth() !== month - 1 ||
      parsed.getDate() !== day
    ) {
      return undefined;
    }
    return parsed;
  }

  private _formatMmDdYyyy(date: Date): string {
    const month = this._leftPad(String(date.getMonth() + 1), 2, '0');
    const day = this._leftPad(String(date.getDate()), 2, '0');
    return `${month}/${day}/${date.getFullYear()}`;
  }

  private _escapeHtml(value: string): string {
    return value
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  private _byId(id: string): HTMLElement | null {
    return this.domElement.querySelector(`#${id}`);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: 'Pricing request form settings'
          },
          groups: [
            {
              groupName: 'SharePoint targets',
              groupFields: [
                PropertyPaneTextField('requestListTitle', { label: 'Pricing list title' }),
                PropertyPaneTextField('modelsListTitle', { label: 'Models list title' }),
                PropertyPaneTextField('statusListTitle', { label: 'Status list title' }),
                PropertyPaneTextField('numberingListTitle', { label: 'Sequential numbering list title' }),
                PropertyPaneTextField('documentsLibraryTitle', { label: 'Documents library title' }),
                PropertyPaneTextField('requestTypePageUrl', { label: 'Request type page URL' }),
                PropertyPaneTextField('listPageUrl', { label: 'Pricing list page URL' })
              ]
            }
          ]
        }
      ]
    };
  }
}
