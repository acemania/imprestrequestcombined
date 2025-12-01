import { Log } from '@microsoft/sp-core-library';
import {
  BaseFormCustomizer
} from '@microsoft/sp-listview-extensibility';
import { spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp";
//import { spfi, SPFx, SPFI } from "@pnp/sp";
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users";
import "@pnp/sp/attachments";
import styles from './ImprestRequestCombinedFormCustomizer.module.scss';
import { FormDisplayMode } from '@microsoft/sp-core-library';
//import { update } from '@microsoft/sp-lodash-subset/lib/index';
//import { List } from '@pnp/sp/lists';

/**
 * If your form customizer uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export interface IImprestRequestCombinedFormCustomizerProperties {
  // This is an example; replace with your own property
  sampleText?: string;
  maiId?: string;
}
interface ImprestRow {
  id: string;
  //title: string;
  personalname: string;
  pfNo: number;
  designation: string;
  rate: number;
  days: number;
  total: number;
}
enum ImprestStage {
  Application = 'Application',
  HOD_AIE = 'HOD/AIE',
  AccountantImprest = 'AccountantImprest',
  AccountingOfficer = 'AccountingOfficer',
  Collection = 'Collection',
  Closed = 'Closed',
  Rejected = 'Rejected'
}
const LOG_SOURCE: string = 'ImprestRequestCombinedFormCustomizer';

export default class ImprestRequestCombinedFormCustomizer
  extends BaseFormCustomizer<IImprestRequestCombinedFormCustomizerProperties> {
  private sp: SPFI;
  private saveHandler: (() => Promise<void>) | null = null;
  //private disposed = false;

  private disposed = false;
  private rows: ImprestRow[] = [];
  private rowCounter: number = 0;
  private newItemId: number = 0;

  public async onInit(): Promise<void> {
    await super.onInit();
    this.sp = spfi().using(SPFx(this.context));
    // Add your custom initialization to this method. The framework will wait
    // for the returned promise to resolve before rendering the form.
    Log.info(LOG_SOURCE, 'Activated ImprestRequestCombinedFormCustomizer with properties:');
    Log.info(LOG_SOURCE, JSON.stringify(this.properties, undefined, 2));
    return Promise.resolve();
  }
  ///////////////////Things to on the form/////////////////////
  private generateFolioNo(): string {
    const prefix = "IMP-";
    const datePart = new Date().toISOString().slice(0, 10).replace(/-/g, '');
    const randomPart = Math.floor(1000 + Math.random() * 9000).toString();
    return `${prefix}-${datePart}-${randomPart}`;
  }
  // Load current user details
  public async loadCurrentUser(): Promise<string> {
    try {
      // ensure the PnP client is initialized on this instance
      if (!this.sp) {
        this.sp = spfi().using(SPFx(this.context));
      }
      const currentUser = await this.sp.web.currentUser.select('Id', 'Title', 'Email')();
      // (document.getElementById("applicant") as HTMLInputElement).value = currentUser.Title || '';
      // (document.getElementById("applicantId") as HTMLInputElement).value = (currentUser.Id || '').toString();
      // (document.getElementById("applicantEmail") as HTMLInputElement).value = currentUser.Email || '';
      // sessionStorage.setItem("currentUserId", (currentUser.Id || '').toString());
      // sessionStorage.setItem("currentUserName", currentUser.Title || '');
      // sessionStorage.setItem("currentUserEmail", currentUser.Email || '');
      //this.userName = currentUser.Title;
      //alert("Current User loaded: " + currentUser.Title);
      return currentUser.Title;
    } catch (error) {
      console.error("Error fetching current user:", error);
    }
    return '';
  }
  // Load Directorates into dropdown
  private async loadDirectorates(selectedId?: number): Promise<void> {
    try {
      if (!this.sp) {
        this.sp = spfi().using(SPFx(this.context));
      }

      const directorates = await this.sp.web.lists
        .getByTitle("Directorates")
        .items.select("Id", "Title")
        .top(200)();

      const dropdown = document.getElementById("branchDept") as HTMLSelectElement;
      if (!dropdown) return;

      dropdown.innerHTML = `<option value="">-- Select Directorate --</option>`;

      directorates.forEach((dir) => {
        const option = document.createElement("option");
        option.value = dir.Id.toString();
        option.text = dir.Title;

        // ✅ auto-select the saved BranchDept
        if (selectedId && dir.Id === selectedId) {
          option.selected = true;
        }

        dropdown.appendChild(option);
      });

    } catch (error) {
      console.error("Error loading Directorates:", error);
    }
  }

  public async render(): Promise<void> {
    // Generate folio number and stage fields
    this.generateFolioNo();
    const mode = this.displayMode;
    const container = document.createElement('div');
    container.className = styles.formContainer;
    container.id = 'customFormContainer';




    const heading = document.createElement('div');
    heading.className = styles.formHeading;
    //heading.innerHTML = `<h2><center>Imprest Warrant - Combined Application Form</center></h2><hr/>`;
    heading.innerHTML = `<h2><center>Imprest Warrant - Application Form</center></h2><hr/>`;
    ////////////////////////////Button manenos
    const buttons = document.createElement('div');
    buttons.className = styles.formButtons;

    if (mode === Number(4)) {
      // View Mode — read-only form
      buttons.innerHTML = `
    <div style="text-align:center;">
      <button id="closeBtn">Close</button>
    </div>
  `;
    } else {

      // New or Edit Mode — allow saving
      buttons.innerHTML = `
    <div style="text-align:center;">
      <button id="cancelBtn">Cancel ❌</button>
      <button id="saveBtn">Save & Continue ✅</button>
    </div>
    
  `;
    }
    const hiddencontenthtml = document.createElement('div');
    hiddencontenthtml.id = 'hiddenContentdiv';
    hiddencontenthtml.innerHTML = `<div class="${styles.imprestRequestCombined}"><div id="hiddenContent" style="display:none;">
       
         <div id="groupDetails" style="width:100%;grid-column: span 3" class="groupDetails"></div>
        </div>    </div>`;

    ////////////////////////////buttons
    this.domElement.appendChild(container); ///inject container
    this.domElement.append(hiddencontenthtml);    ///inject hidden content for group details
    this.domElement.appendChild(buttons); ///inject buttons
    this.domElement.prepend(heading); ///inject heading at the begining of the form

    // --- Handle Close button (for View mode) ---
    document.getElementById("closeBtn")?.addEventListener("click", () => {
      //window.history.back();
      location.href = `${this.context.pageContext.web.absoluteUrl}/Lists/Imprest%20Request`;
    });
    // --- Handle Cancel button (for New/Edit mode) ---
    document.getElementById("cancelBtn")?.addEventListener("click", () => {
      if (confirm("Are you sure you want to cancel? Unsaved changes will be lost.")) {
        //window.history.back();
        location.href = `${this.context.pageContext.web.absoluteUrl}/Lists/Imprest%20Request`;
      }
    });
    444
    // Attach event listener for checkbox toggle
    // const checkbox = document.getElementById('toggleCheckbox') as HTMLInputElement | null;

    // if (checkbox) {
    //   checkbox.addEventListener('change', () => this.showLinestoggleContent());
    //   alert("Checkbox listener attached.");
    // }
    // else {
    //   alert("Checkbox not found.");
    // }
    /// --- Prepare form based on mode ---
    const isNew = mode === Number(8);
    const isEdit = mode === Number(6);
    const isView = mode === Number(4);
    //const formMode = isNew ? "New" : isEdit ? "Edit" : "View";
    const item = this.context.item as any || {};
    const itemId = item?.Id ?? this.context.itemId ?? null;
    const stage = item?.ImprestApplicationStatus || ImprestStage.Application;

    // --- Handle Save button (for New/Edit mode) ---
    if (!isView) {
      /// test child save

      ///
      const saveBtn = document.getElementById("saveBtn");
      this.saveHandler = async () => {
        console.log("Save button clicked");
        console.log("Current Stage on Save:", stage);
        if (this.disposed) return;

        try {
          const updates = await this.collectFieldValues(stage);
          const nextStage = this.getNextStage(stage, updates);
          //const list = this.sp.web.lists.getByTitle('Imprest Request Combined');
          const list = this.sp.web.lists.getByTitle('Imprest Request');
          console.log("Collected Updates:", updates);
          // Show progress
          //this.safeContext.statusRenderer.displayLoadingIndicator(this.domElement, "Saving...");

          if (isNew) {
            // await list.items.add({
            //   ...updates,
            const result = await list.items.add({
              ...updates,
              // uploadAttachments(itemId, stage),
              //ImprestApplicationStatus: ImprestStage.Application // stop updating stage here
            });
            this.newItemId = result.Id;
            console.log("New Results:", result);
            // alert("New Item ID:" + this.newItemId);
            const checked = (document.getElementById('toggleCheckbox') as HTMLInputElement)?.checked;
            // await this.handleSave();
            if (checked && this.newItemId > 0) {
              //setTimeout(async () => {
              await this.handleSave();
              //alert("Inside loop New Item ID:" + this.newItemId);

              // }, 1000);
            }


          } else if (isEdit && itemId) {
            console.log("Item ID on Edit Save:", nextStage);
            await list.items.getById(itemId).update({
              ...updates,
              //ImprestApplicationStatus: nextStage // stop updating stage here

            });
          } else {
            alert("Cannot save: item ID missing or form mode invalid.");
            return;
          }
          alert("✅ Saved successfully!");
          setTimeout(() => {
            window.location.href = `${this.context.pageContext.web.absoluteUrl}/Lists/Imprest%20Request`;
          }, 1000);
          // Success feedback
          //this.safeContext.statusRenderer.clearLoadingIndicator(this.domElement);

          //this.safeContext.statusRenderer.showInformation(`✅ Saved successfully${isEdit ? `. Moved to stage: ${nextStage}` : ""}`);
        } catch (err) {
          console.error("Error saving item:", err);
          //  this.safeContext.statusRenderer.clearLoadingIndicator(this.domElement);
          // this.safeContext.statusRenderer.showError("❌ Failed to save. Please try again.");
          alert("❌ Failed to save. Please try again.");
        }
      };

      saveBtn?.addEventListener("click", this.saveHandler);
      //await this.handleSave();
      //saveBtn?.addEventListener("click", () => this.handleSave());

    }


    //const item = this.context.item as any || {};//const item = this.context.item || {};
    console.log("Form Mode:", mode);
    console.log("Item ID:", this.context.itemId);
    switch (mode) {
      case FormDisplayMode.New:
        //container.innerHTML = `<div>${this.renderStageFieldsNew(item)}</div>`;

        const stageFields = await this.renderStageFieldsNew(item);

        // Inject HTML structure
        //this.domElement.innerHTML 
        //alert("Rendering New Form");

        container.innerHTML += `
    
        ${stageFields} 
        
      
    
  `;
        // ✅ NOW the checkbox exists — safe to attach listener
        setTimeout(() => {
          const checkbox = document.getElementById('toggleCheckbox') as HTMLInputElement | null;
          if (checkbox) {
            checkbox.addEventListener('change', () => this.showLinestoggleContent());
            console.log("Checkbox listener attached ✅");
          } else {
            console.log("Checkbox still not found ❌");
          }
        }, 100);

        break;
      case FormDisplayMode.Edit:
        const stage = item?.ImprestApplicationStatus || ImprestStage.Application;
        console.log("Current Stage:", stage);
        container.innerHTML = `${this.renderStageFields(stage, item)}`;
        break;
      case FormDisplayMode.Display:
        container.innerHTML = '' + this.renderStageFieldsView(item.ImprestApplicationStatus || ImprestStage.Application, item);
        break;
      default:
        container.innerHTML = '<h3>Unknown Form Mode</h3><p>Unable to determine form state.</p>';
        break;
    }
    const genFolioBtn = container.querySelector('#genFolioNo') as HTMLButtonElement;
    genFolioBtn?.addEventListener('click', (e) => {
      e.preventDefault();
      const folioNo = this.generateFolioNo();
      const folioInput = container.querySelector('#folioNo') as HTMLInputElement;
      if (folioInput) {
        folioInput.value = folioNo;
      }
    });


  }
  private async showLinestoggleContent() {
    const checkbox = document.getElementById('toggleCheckbox') as HTMLInputElement | null;
    const content = document.getElementById('hiddenContent');
    const groupDetails = document.getElementById('groupDetails') as HTMLElement | null;
    const imprestamount = document.getElementById('imprest') as HTMLInputElement | null;
    const amountInWords = document.getElementById('amountInWords') as HTMLInputElement | null;
    if (checkbox && content && groupDetails) {
      groupDetails.innerHTML = ''; // Clear previous content
      //if (checkbox && content) {
      if (checkbox.checked) {
        content.style.display = 'block';
        const ui = await this.renderUI(true);
        if (imprestamount) imprestamount.value = '0';// reset imprest amount
        if (amountInWords) amountInWords.value = '';// reset amount in words
        groupDetails.appendChild(ui); // Inject new UI
      } else {
        content.style.display = 'none';
        const ui = await this.renderUI(true);
        groupDetails.appendChild(ui); // Inject new UI

      }
    }
  }

  /** Stage-specific fields */ //For editing forms
  public renderStageFields(stage: string, item: any): string {
    // auto-fill Applicant
    //await this.loadCurrentUser();
    //this.loadCurrentUser();
    this.loadCurrentUser().then(() => {
      console.log(sessionStorage.getItem("currentUserName"));
    });
    //this.loadDirectorates();
    sessionStorage.setItem("currentStage", stage);
    console.log("Rendering fields for stage:", stage);
    console.log(sessionStorage)
    const currentUserName = this.loadCurrentUser();
    console.log("Current User Name:", currentUserName);
    this.loadDirectorates(item.BranchDeptId || item.BranchDept?.Id);

    switch (stage) {
      case ImprestStage.Application:
        setTimeout(() => this.attachImprestAmountListener(), 100); // attach after DOM is ready
        return `
    
      <label>Applicant
    <input type="text" id="applicant" value="${item.Applicant?.Title || ''}" />
      <input type="hidden" id="applicantId" />
      <input type="hidden" id="applicantEmail" /></label>
    <label>Personal Number
    <input type="text" id="personalNumber" value="${item.PersonalNumber || ''}" /></label>
    <!-- label>Branch/Dept
    <input type="text" id="branchDept" value="${item.BranchDept?.Title || ''}" />
    </label -->

            <label>Directorate
            <select id="branchDept" class="border p-2 w-full rounded">
              <option value="">-- Select Directorate --</option>
            </select></label>
         
    <label>Designation
    <input type="text" id="designation" value="${item.Designation || ''}" />
  </label>
    <label>Ministry
    <input type="text" readonly id="ministry" value="OAG" /></label>
     <label>Description of Activity
    <textarea id="natureOfDuty">${item.NatureOfDuty || ''}</textarea>
  </label>
  
    <label>Imprest Amount
    <input type="number" id="imprest" value="${item.Imprest || ''}" />
  </label>
    <label>Amount in Words
    <input type="text" id="amountInWords" readonly value="${item.AmountInWords || ''}" />
  </label>
    <label>Applicant Date
    <input type="date" id="applicantDate" value="${item.ApplicantDate ? item.ApplicantDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]}" /></label>
   <!-- label>Proposed Itinerary
    <input type="text" id="proposedItinerary" value="${item.ProposedItinerary || ''}" />
  </label -->
   <label>No. of Days Approved
    <input type="text" id="estimatedDays" value="${item.EstimatedDays || ''}" /></label>

 
  <label for="applicationComplete"><center>
      <input type="checkbox" id="applicationComplete"  ${item.ApplicationComplete ? 'checked' : ''} />  Is Application Complete?</center>
   </label>
     <!-- label>Financial Year
    <input type="text" id="financialYear" value="${item.FinancialYear?.Title || ''}" /></label -->
    <!-- label>Combined Scanned Document (PDF): <input type="file" id="CombinedDocument" accept=".pdf,.zip,.doc,.docx" /></label -->
 


  `;
      case ImprestStage.HOD_AIE:
        //const hodCurrentUserName = sessionStorage.getItem("currentUserName") || '';
        const HoDuserName = this.context.pageContext.user.displayName;
        return `
   
      <label>HOD(Head of Directorate) Name
      <input type="text" id="hodName" readonly value="${item.HODName?.Title || HoDuserName}" /></label>
       <label>HOD Date
      <input type="date" id="hodDate" value="${item.HODDate ? item.HODDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]} " /></label>
      <label><center>
      <input type="checkbox" id="hodReviewed" ${item.HeadofDepartmentorAIEHolderReviewed ? 'checked' : ''} />Have you reviewed?</center></label>
    
      <label>Approval Status
            <select id="approvalHOD" class="border p-2 w-full rounded">
              <option value="">-- Select Approval--</option>
              <option value="Approved">Approved</option>
              <option value="Rejected">Rejected</option>
              <option value="SendBack2User">Send to User</option>
              </select></label>
              <label>Reason for Rejection / Comments
              <textarea id="hodComments">${item.HODComments || ''}</textarea></label>
             <label></label>
             <label>
             <a href="https://oagkenya.sharepoint.com/sites/OagHome/SitePages/ImprestWarrantReport.aspx?ItemID=${this.context.pageContext.listItem?.id}" target="_blank" id="openPopupBtn"> <center> <button> View imprest application </button> </center> </a>   </label> 
    
  `;
      case ImprestStage.AccountantImprest:
        //const AccountantImprestCurrentUserName = sessionStorage.getItem("currentUserName") || '';
        const userNameAccounts = this.context.pageContext.user.displayName;
        return `
    <label>Accountant Imprest Officer
      <input type="text" id="imprestAccountant" readonly value="${item.ImprestAccountant?.Title || userNameAccounts}" /></label>
      <label>Review Date
      <input type="date" id="imprestAccountantDate" value="${item.ImprestAccountantDate ? item.ImprestAccountantDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]}" /></label>
      <label>Folio No.
      <input type="text" id="folioNo" value="${item.FolioNo || ''}" /><button id="genFolioNo" > Generate Imprest Folio No. </button></label>
      <label><center>
      <label>Imprest Number <i>(Used to surrender imprest)</i>
      <input type="text" id="folioNo" value="${item.Title || ''}" /><button id="genFolioNo" > Generate Imprest No. </button></label><p></p>
      <label><center>
      <input type="checkbox" id="accountantReview" ${item.AccountantImprestReview ? 'checked' : ''} />Have you Reviewed?</center></label>
    <label><a href="https://oagkenya.sharepoint.com/sites/OagHome/SitePages/ImprestWarrantReport.aspx?ItemID=${this.context.pageContext.listItem?.id}" target="_blank" id="openPopupBtn"> <center> <button> View imprest application </button> </center> </a>   </label> 
  `;
      case ImprestStage.AccountingOfficer: //DAG CS level
        const DAGUserName = this.context.pageContext.user.displayName;
        return `
   
      <label>DAG CS - Accounting Officer  
      <input type="text" id="accountingOfficer" readonly value="${item.AccountingOfficer?.Title || DAGUserName}" /></label>
      <label>Date
      <input type="date" id="accountingOfficerDate" value="${item.AccountingOfficerDate ? item.AccountingOfficerDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]}" /></label>
       <label>Approval
      <select id="accountingApproval">
      <option value="">-- Select Approval --</option>
        <option value="Approve" ${item.AccountingApproval === 'Approve' ? 'selected' : ''}>Approve</option>
        <option value="Reject" ${item.AccountingApproval === 'Reject' ? 'selected' : ''}>Reject</option>
      </select>
      </label><label>Reason for Rejection / Comments
              <textarea id="AccountingOfficerComments">${item.AccountingOfficerComments || ''}</textarea></label>
             <label></label>
        <label><center>
      <input type="checkbox" id="accountingOfficerReview" ${item.AccountingOfficerReview ? 'checked' : ''} />DAG CS, have you Reviewed?</center></label>
       <label><a href="https://oagkenya.sharepoint.com/sites/OagHome/SitePages/ImprestWarrantReport.aspx?ItemID=${this.context.pageContext.listItem?.id}" target="_blank" id="openPopupBtn"> <center> <button> View imprest application </button> </center> </a>   </label> 
    
  `;
      case ImprestStage.Collection:
        const CollectionUserName = this.context.pageContext.user.displayName;
        return `
    
      <label>Imprest Holder Collection 
      <input type="text" id="imprestHolder" value="${item.ImprestHolder?.Title || CollectionUserName}" /></label>
      <label>Receipt Date
      <input type="date" id="receiptDate" value="${item.ReceiptDate ? item.ReceiptDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]}" /></label>
      <label>No. of Days Approved
      <input type="text" id="estimatedDays" readonly value="${item.EstimatedDays || ''}" /></label>
      <label>Surrender Date
      <input type="date" id="surrenderDate" value="${item.SurrenderDate?.split('T')[0] || ''}" /></label>
      <label><center>
      <input type="checkbox" id="acknowledgeReceipt" ${item.AcknowledgeReceiptImprest ? 'checked' : ''} />Acknowledge Receipt</center></label>
    <label> <a href="https://oagkenya.sharepoint.com/sites/OagHome/SitePages/ImprestWarrantReport.aspx?ItemID=${this.context.pageContext.listItem?.id}" target="_blank" id="openPopupBtn"> <center> <button> View imprest application </button> </center> </a>   </label> 
  `;
      case ImprestStage.Closed:
      case ImprestStage.Rejected:
        return `
    <div class="formContainer" style="grid-column: span 3;">
      <label>
      <a href="https://oagkenya.sharepoint.com/sites/OagHome/SitePages/ImprestWarrantReport.aspx?ItemID=${this.context.pageContext.listItem?.id}" target="_blank" id="openPopupBtn"> <center> <button>Print Preview/button> </center> </a>   </label> 
    </div>
  `;
      default:
        return '<div>Invalid stage</div>';
    }


  }


  public async renderStageFieldsNew(item: any): Promise<string> {

    // auto-fill Applicant
    //await this.loadCurrentUser();
    this.loadCurrentUser();
    this.loadDirectorates();

    const checkbox = document.getElementById('toggleCheckbox') as HTMLInputElement | null;
    const imprest = document.getElementById('imprest') as HTMLInputElement | null;
    const amountInWords = document.getElementById('amountInWords') as HTMLInputElement | null;
    if (checkbox?.checked) {
      checkbox.addEventListener('change', () => this.showLinestoggleContent());
      imprest?.addEventListener('input', () => {
        const amount = parseFloat(imprest.value) || 0;
        //const amountInWords = document.getElementById('amountInWords') as HTMLInputElement | null;
        if (amountInWords) {
          amountInWords.value = this.numToWords(amount).charAt(0).toUpperCase() + this.numToWords(amount).slice(1) + " only";
        };
      });
      if (imprest) { imprest.disabled = true; }
    }
    else {
      imprest?.removeEventListener('input', () => {
        const amount = parseFloat(imprest.value) || 0;
        //const amountInWords = document.getElementById('amountInWords') as HTMLInputElement | null;
        if (amountInWords) {
          amountInWords.value = this.numToWords(amount).charAt(0).toUpperCase() + this.numToWords(amount).slice(1) + " only";
        };
        setTimeout(() => this.attachImprestAmountListener(), 100); // give time for DOM to render
        this.attachImprestAmountListener();
        if (imprest) { imprest.disabled = false; }

        console.log("Imprest amount listener removed.");

      });
      //
      setTimeout(() => this.attachImprestAmountListener(), 100); // give time for DOM to render
      this.attachImprestAmountListener();
      console.log("Imprest amount listener attached.");

    }
    setTimeout(() => this.attachImprestAmountListener(), 100); // give time for DOM to render
    this.attachImprestAmountListener();
    console.log("Imprest amount listener attached.");

    const currentUser = this.context.pageContext.user.displayName;

    return `
  
      <p></p>
      <center> <label for="toggleCheckbox"><input type="checkbox" id="toggleCheckbox">
     Is it a group ?</center></label><br/><br/>
    <label>Applicant
    <input type="text" id="applicant" value="${item.Applicant?.Title || currentUser}" />
    <input type="hidden" id="applicantId" />
    <input type="hidden" id="applicantEmail" /></label>
    <label>Personal Number
    <input type="text" id="personalNumber" value="${item.PersonalNumber || ''}" /></label>
    <!-- label>Directorate
    <input type="text" id="branchDept" value="${item.BranchDept?.Title || ''}" />
    </label -->

            <label>Directorate
            <select id="branchDept" class="border p-2 w-full rounded">
              <option value=""${item.BranchDept?.FieldId || ''}" ">-- Select Directorate --</option>
            </select></label>
         
    <label>Designation
    <input type="text" id="designation" value="${item.Designation || ''}" />
  </label>
    <label>Ministry
    <input type="text" readonly id="ministry" value="OAG" />
  </label>
      <!-- label>Proposed Itinerary
    <input type="text" id="proposedItinerary" value="${item.ProposedItinerary || ''}" />
  </label -->
  <label>Applicant Date
    <input type="date" id="applicantDate" value="${item.ApplicantDate?.split('T')[0] || ''}" /></label>
    <label>Imprest Amount
    <input type="number" id="imprest" value="${item.Imprest || ''}" />
  </label>
  <label>Amount in Words
    <input type="text" id="amountInWords" readonly value="${item.AmountInWords || ''}" />
  </label>
    <label>Description of Activity
    <textarea id="natureOfDuty">${item.NatureOfDuty || ''}</textarea>
  </label>
  
   <label>No. of Days Approved
    <input type="text" id="estimatedDays" value="${item.EstimatedDays || ''}" /></label>
  <!-- label>Applicant Date
    <input type="date" id="applicantDate" value="${item.ApplicantDate?.split('T')[0] || ''}" /></label -->
 
  <label for="applicationComplete"><center>
      <input type="checkbox" id="applicationComplete"  ${item.ApplicationComplete ? 'checked' : ''} />  Is Application Complete?</center>
   </label>
     <!-- label>Financial Year
    <input type="text" id="financialYear" value="${item.FinancialYear?.Title || ''}" /></label -->
    
    <!-- label>Combined Scanned Document (PDF): <input type="file" id="CombinedDocument" accept=".pdf,.zip,.doc,.docx" /></label -->



  `;

  }
  public renderStageFieldsView(stage: string, item: any): string {
    // auto-fill Applicant
    //await this.loadCurrentUser();
    //this.loadCurrentUser();
    this.loadCurrentUser().then(() => {
      console.log(sessionStorage.getItem("currentUserName"));
    });
    //this.loadDirectorates();
    sessionStorage.setItem("currentStage", stage);
    console.log("Rendering fields for stage:", stage);
    console.log(sessionStorage)
    const currentUserName = this.loadCurrentUser();
    console.log("Current User Name:", currentUserName);
    this.loadDirectorates(item.BranchDeptId || item.BranchDept?.Id);
    return `<div class="viewformContainer" readonly style="grid-column: span 3;margin:0px 80px 0px 80px;" contenteditable="false">
<h3><center> Viewing Imprest Request Application Details</center></h3><p></p>
<label>Applicant
    <input type="text" id="applicant" readonly  value="${item.Applicant?.Title || ''}" />
          <input type="hidden" id="applicantId" />
      <input type="hidden" id="applicantEmail" /></label>
    <label>Personal Number
    <input type="text" id="personalNumber" readonly  value="${item.PersonalNumber || ''}" /></label>
    <!-- label>Branch/Dept
    <input type="text" id="branchDept"disabled value="${item.BranchDept?.Title || ''}" />
    </label -->

            <label>Directorate
            <select id="branchDept" disabled class="border p-2 w-full rounded">
              <option value="">-- Select Directorate --</option>
            </select></label>
         
    <label>Designation
    <input type="text" id="designation" readonly  value="${item.Designation || ''}" />
  </label>
    <label>Ministry
    <input type="text" readonly id="ministry" value="OAG" /></label>
     <label>Description of Activity
    <textarea readonly  id="natureOfDuty">${item.NatureOfDuty || ''}</textarea>
  </label>
  
    <label>Imprest Amount
    <input type="number" readonly  id="imprest" value="${item.Imprest || ''}" />
  </label>
    <label>Amount in Words
    <input type="text" id="amountInWords" readonly value="${item.AmountInWords || ''}" />
  </label>
  
   <!-- label>Proposed Itinerary
    <input type="text" id="proposedItinerary" readonly  value="${item.ProposedItinerary || ''}" />
  </label -->
   <label>No. of Days Approved
    <input type="text" id="estimatedDays" readonly  value="${item.EstimatedDays || ''}" /></label>
  <label>Applicant Date
    <input type="date" id="applicantDate" readonly  value="${item.ApplicantDate ? item.ApplicantDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]}" /></label>
 
  <label for="applicationComplete"><center>
      <input type="checkbox" id="applicationComplete" disabled  ${item.ApplicationComplete ? 'checked' : ''} />  Is Application Complete?</center>
   </label>
     <!-- label>Financial Year
    <input type="text" id="financialYear" readonly  value="${item.FinancialYear?.Title || ''}" /></label -->
    <!-- label>Combined Scanned Document (PDF): <input type="file" id="CombinedDocument" accept=".pdf,.zip,.doc,.docx" /></label -->
 

<div><h2> Head of Directorate </h2>
 
           
   
      <label>HOD(Head of Directorate) Name
      <input type="text" id="hodName" readonly value="${item.HODName?.Title || ''}" /></label>
       <label>HOD Date
      <input type="date" id="hodDate" readonly  value="${item.HODDate ? item.HODDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]} " /></label>
      <label><center>
      <input type="checkbox" readonly id="hodReviewed" ${item.HeadofDepartmentorAIEHolderReviewed ? 'checked' : ''} />Have you reviewed?</center></label>
    
      <label>Approval Status
            <select id="approvalHOD" disabled class="border p-2 w-full rounded">
              <option value="">-- Select Approval--</option>
              <option value="Approved">Approved</option>
              <option value="Rejected">Rejected</option>
              <option value="SendBack2User">Send to User</option>
              </select></label>
              <label>Reason for Rejection / Comments
              <textarea readonly  id="hodComments">${item.HODComments || ''}</textarea></label>

             <label></label></div>
<div>
      <h2> Deputy Auditor General CS level</h2>
          
      <label>DAG CS - Accounting Officer  
      <input type="text" id="accountingOfficer" readonly value="${item.AccountingOfficer?.Title || ''}" /></label>
      <label>Date
      <input type="date" id="accountingOfficerDate" readonly  value="${item.AccountingOfficerDate ? item.AccountingOfficerDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]}" /></label>
       <label>Approval
      <select readonly  id="accountingApproval">
      <option value="">-- Select Approval --</option>
        <option value="Approve" ${item.AccountingApproval === 'Approve' ? 'selected' : ''}>Approve</option>
        <option value="Reject" ${item.AccountingApproval === 'Reject' ? 'selected' : ''}>Reject</option>
      </select>
      </label><label>Reason for Rejection / Comments
              <textarea readonly  id="AccountingOfficerComments">${item.AccountingOfficerComments || ''}</textarea></label>
             <label></label>
        <label><center>
      <input type="checkbox" disabled id="accountingOfficerReview" ${item.AccountingOfficerReview ? 'checked' : ''} />DAG CS, have you Reviewed?</center></label>
    
</div>
    
 <div>
     <h2>Imprest Accountant </h2>
       
    <label>Accountant Imprest Officer
      <input type="text" id="imprestAccountant" readonly value="${item.ImprestAccountant?.Title || ''}" /></label>
      <label>Review Date
      <input type="date" id="imprestAccountantDate" readonly  value="${item.ImprestAccountantDate ? item.ImprestAccountantDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]}" /></label>
      <label>Folio No.
      <input type="text" readonly  id="folioNo" value="${item.FolioNo || ''}" /><button id="genFolioNo" > Generate Imprest Folio No. </button></label>
      <label><center>
      <label>Imprest Number <i>(Used to surrender imprest)</i>
      <input type="text" readonly  id="folioNo" value="${item.Title || ''}" /><button id="genFolioNo" > Generate Imprest No. </button></label><p></p>
      <label><center>
      <input type="checkbox" disabled  id="accountantReview" ${item.AccountantImprestReview ? 'checked' : ''} />Have you Reviewed?</center></label>
   
</div>

<div>
   
<h2> Collection Details</h2>
        
    
      <label>Imprest Holder Collection 
      <input type="text" id="imprestHolder" readonly  value="${item.ImprestHolder?.Title || ''}" /></label>
      <label>Receipt Date
      <input type="date" id="receiptDate"readonly  value="${item.ReceiptDate ? item.ReceiptDate?.split('T')[0].trim() : new Date().toISOString().split('T')[0]}" /></label>
      <label>No. of Days Approved
      <input type="text" id="estimatedDays" readonly  readonly value="${item.EstimatedDays || ''}" /></label>
      <label>Surrender Date
      <input type="date" id="surrenderDate"readonly  value="${item.SurrenderDate?.split('T')[0] || ''}" /></label>
      <label><center>
      <input type="checkbox" disabled id="acknowledgeReceipt" ${item.AcknowledgeReceiptImprest ? 'checked' : ''} />Acknowledge Receipt</center></label>
    
 
      case ImprestStage.Closed:
      case ImprestStage.Rejected:
        
    <div class="formContainer" style="grid-column: span 3;">
      <label>Print Preview</label>
      <textarea readonly  readonly>${item.PrintPreview || 'No preview available'}</textarea>
    </div>

</div>
</div>
 
  `;


  }

  private attachImprestAmountListener(): void {
    const imprestInput = document.getElementById("imprest") as HTMLInputElement | null;
    const amountInWordsInput = document.getElementById("amountInWords") as HTMLInputElement | null;

    if (!imprestInput || !amountInWordsInput) return;

    imprestInput.addEventListener("blur", () => {
      const value = imprestInput.value.trim();

      if (value === "" || isNaN(Number(value))) {
        amountInWordsInput.value = "";
        return;
      }

      // Convert number to words using your numToWords function
      const amountInWords = this.numToWords(Number(value));
      amountInWordsInput.value =
        amountInWords.charAt(0).toUpperCase() + amountInWords.slice(1) + " only";
    });
  }


  public onDispose(): void {
    // This method should be used to free any resources that were allocated during rendering.

    //this.attachEventListeners();
    this.saveHandler;///////////////////////////remove if causing issues
    super.onDispose();

  }



  /////////////////////////////////////////////////////////////////////
  //////////////////////ADD DETAILS LINES HERE- FOR THOSE TRAVELLING IN GROUPS///////////////////////////
  /////////////////////////////////////////////////////////////////////

  private async renderUI(toggle: boolean): Promise<HTMLElement> {
    const container = document.createElement('div');
    container.className = styles.imprestRequestMultiple;
    if (toggle) {
      container.innerHTML = `
    <div class="${styles.container}">
      <h2 class="${styles.title}">Group Imprest Request Details</h2>
      
      <div class="${styles.tableWrapper}">
        <table class="${styles.table}" id="imprestTable">
          <thead>
            <tr>
              <!-- th>Title (ID)</th -->
              <th>PersonName</th>
              <th>PF No</th>
              <th>Designation</th>
              <th>Rate</th>
              <th>Days</th>
              <th>Total</th>
              <th>Actions</th>
            </tr>
          </thead>
          <tbody id="tableBody">
          </tbody>
        </table>
      </div>

      <div class="${styles.buttonGroup}">
        <button id="addRowBtn" class="${styles.btnPrimary}">+ Add Row</button>
      </div>

      <!-- div class="${styles.actionGroup}">
        <!-- button id="saveBtn" class="${styles.btnSuccess}">Save</button -->
        <!-- button id="cancelBtn" class="${styles.btnSecondary}">Cancel</button -->
      </div -->
    </div>
  `;
    }
    else {
      container.innerHTML = `<div><h3>Please check the "Show my imprest delegation" checkbox to add group details.</h3></div>`;
    }
    this.domElement.appendChild(container);
    this.loadInitialData();

    return container;
  }
  private loadInitialData(): void {

    this.attachEventListeners();
    // Initialize with empty row for new entries
    if (this.rows.length === 0) {
      this.addNewRow();
    } else {
      this.renderRows();
    }
  }
  private renderRows(): void {
    const tbody = document.getElementById('tableBody');
    if (!tbody) return;
    const existingRows = tbody.querySelectorAll('tr');

    existingRows.forEach((tr, index) => {
      const nameInput = tr.querySelector('.nameInput') as HTMLInputElement;
      const pfNoInput = tr.querySelector('.pfNoInput') as HTMLInputElement;
      const designationInput = tr.querySelector('.designationInput') as HTMLInputElement;
      const rateInput = tr.querySelector('.rateInput') as HTMLInputElement;
      const daysInput = tr.querySelector('.daysInput') as HTMLInputElement;
      const totalCell = tr.querySelector('.totalCell') as HTMLElement;

      if (this.rows[index]) {
        this.rows[index].personalname = nameInput?.value || '';
        this.rows[index].pfNo = parseFloat(pfNoInput?.value) || 0;
        this.rows[index].designation = designationInput?.value || '';
        this.rows[index].rate = parseFloat(rateInput?.value) || 0;
        this.rows[index].days = parseFloat(daysInput?.value) || 0;
        this.rows[index].total = parseFloat(totalCell?.textContent || '0') || 0;
      }
    });

    tbody.innerHTML = '';

    this.rows.forEach((row, index) => {
      const tr = document.createElement('tr');
      tr.className = styles.tableRow;
      tr.id = `row-${row.id}`;
      // <!-- td><input type="text" class="titleInput" value="${//this.escapeHtml(row.title)}" placeholder="ID from Master List" /></td -->
      tr.innerHTML = `
       
        <td><input type="text" class="nameInput" value="${this.escapeHtml(row.personalname)}" placeholder="Name" /></td>
        <td><input type="number" class="pfNoInput" value="${row.pfNo || ''}" placeholder="PF No" /></td>
        <td><input type="text" class="designationInput" value="${this.escapeHtml(row.designation)}" placeholder="Designation" /></td>
        <td><input type="number" class="rateInput" value="${row.rate || ''}" placeholder="Rate" step="0.01" /></td>
        <td><input type="number" class="daysInput" value="${row.days || ''}" placeholder="Days" step="0.01" /></td>
        <td class="totalCell">${row.total.toFixed(2)}</td>
        <td>
          <button class="removeBtn" data-row-id="${row.id}" title="Remove Row">🗑️</button>
        </td>
      `;
      tbody.appendChild(tr);

      // Attach event listeners to inputs for real-time calculation
      const rateInput = tr.querySelector('.rateInput') as HTMLInputElement;
      const daysInput = tr.querySelector('.daysInput') as HTMLInputElement;
      const totalCell = tr.querySelector('.totalCell') as HTMLElement;
      const Imprest = document.getElementById('imprest') as HTMLInputElement;
      const amountInWords = document.getElementById('amountInWords') as HTMLInputElement;
      var ImprestAmountFromDetails = 0;



      const updateTotal = (): void => {
        const rate = parseFloat(rateInput.value) || 0;
        const days = parseFloat(daysInput.value) || 0;
        const total = rate * days;
        if (totalCell) {
          totalCell.textContent = total.toFixed(2);
        }
        row.total = total;
        // Update Imprest Amount based on sum of all totals
        ImprestAmountFromDetails = this.rows.reduce((sum, r) => sum + r.total, 0);
        if (Imprest) {
          Imprest.value = ImprestAmountFromDetails.toFixed(2);
          amountInWords.value = this.numToWords(ImprestAmountFromDetails).charAt(0).toUpperCase() + this.numToWords(ImprestAmountFromDetails).slice(1) + " only";
        }

      };

      rateInput?.addEventListener('input', updateTotal);
      daysInput?.addEventListener('input', updateTotal);
      Imprest?.addEventListener('input', updateTotal);

      ;
    });

    this.attachRemoveButtons();
  }

  private addNewRow(): void {
    const newRow: ImprestRow = {
      id: `row-${this.rowCounter++}`,
      // title: '',
      personalname: '',
      pfNo: 0,
      designation: '',
      rate: 0,
      days: 0,
      total: 0
    };
    this.rows.push(newRow);
    this.renderRows();
  }

  private removeRow(rowId: string): void {
    this.rows = this.rows.filter(row => row.id !== rowId);
    if (this.rows.length === 0) {
      this.addNewRow();
    } else {
      this.renderRows();
    }
  }
  private attachEventListeners(): void {
    const addBtn = document.getElementById('addRowBtn');
    const saveBtn = document.getElementById('saveBtn');
    const cancelBtn = document.getElementById('cancelBtn');

    addBtn?.addEventListener('click', () => this.addNewRow());
    saveBtn?.addEventListener('click', () => this.handleSave());
    cancelBtn?.addEventListener('click', () => this.handleCancel());
  }

  private attachRemoveButtons(): void {
    const removeButtons = document.querySelectorAll('.removeBtn');
    removeButtons.forEach(btn => {
      btn.addEventListener('click', (e) => {
        const rowId = (e.target as HTMLElement).getAttribute('data-row-id');
        if (rowId) {
          this.removeRow(rowId);
        }
      });
    });
  }

  private gatherFormData(): void {
    const tableBody = document.getElementById('tableBody');
    if (!tableBody) return;

    const rows = tableBody.querySelectorAll('tr');
    rows.forEach((tr, index) => {
      if (index < this.rows.length) {
        //const titleInput = tr.querySelector('.titleInput') as HTMLInputElement;
        const personalnameInput = tr.querySelector('.nameInput') as HTMLInputElement;
        const pfNoInput = tr.querySelector('.pfNoInput') as HTMLInputElement;
        const designationInput = tr.querySelector('.designationInput') as HTMLInputElement;
        const rateInput = tr.querySelector('.rateInput') as HTMLInputElement;
        const daysInput = tr.querySelector('.daysInput') as HTMLInputElement;

        // this.rows[index].title = titleInput?.value || '';
        this.rows[index].personalname = personalnameInput?.value || '';
        this.rows[index].pfNo = parseFloat(pfNoInput?.value) || 0;
        this.rows[index].designation = designationInput?.value || '';
        this.rows[index].rate = parseFloat(rateInput?.value) || 0;
        this.rows[index].days = parseFloat(daysInput?.value) || 0;
        this.rows[index].total = this.rows[index].rate * this.rows[index].days;
      }
    });
  }

  // private handleSave(): void {
  //   this.gatherFormData();

  //   // Filter out empty rows
  //   const validRows = this.rows.filter(row =>
  //     row.title.trim() !== '' || row.name.trim() !== ''
  //   );

  //   if (validRows.length === 0) {
  //     alert('Please add at least one item before saving.');
  //     return;
  //   }

  //   Log.info(LOG_SOURCE, 'Saving data: ' + JSON.stringify(validRows, undefined, 2));

  //   // Store data in a format that can be used by other parts of the application
  //   sessionStorage.setItem('imprestData', JSON.stringify(validRows));
  //   alert('Data prepared for saving: ' + JSON.stringify(validRows, undefined, 2));
  //   const imprestData = sessionStorage.getItem('imprestData');
  //   console.log('Imprest Data to be saved:', imprestData);

  //   //const list = this.sp.web.lists.getByTitle("Imprest Requests");
  //   const list = this.sp.web.lists.getByTitle("ImprestRequestMultipleApplication");
  //   // You can now use 'list' to add or update items in the "Imprest Requests" SharePoint list. 
  //   list.items.add({ ...{ ImprestDetails: imprestData } }).then(() => {
  //     alert('Data saved to SharePoint list successfully!');
  //     this.formSaved();
  //   }).catch((error) => {
  //     console.error('Error saving data to SharePoint list:', error);
  //     alert('Error saving data. Please try again.');
  //   });

  // }

  private async handleSave(): Promise<string | void> {
    this.gatherFormData();

    // Filter out empty rows
    const validRows = this.rows.filter(row =>
      row.personalname.trim() !== '' || row.rate <= 0 || row.designation.trim() !== '' || row.pfNo <= 0 || row.days <= 0
    );

    if (validRows.length === 0) {
      alert('Please add at least one item before saving.');
      return;
    }

    Log.info(LOG_SOURCE, 'Saving data: ' + JSON.stringify(validRows, undefined, 2));

    // Reference your SharePoint list
    const list = this.sp.web.lists.getByTitle("ImprestRequestMultipleApplication");
    console.log('Collect Values:', this.collectFieldValues);
    console.log('Valid rows to be saved:', validRows);
    //const stage = sessionStorage.getItem("currentStage") || '';
    // const updates = this.collectFieldValues;
    //console.log(this.getNextStage(stage, updates));
    if (this.newItemId > 0) {
      try {
        // Loop through each row and add as a separate item
        for (const row of validRows) {
          // alert(this.newItemId);
          console.log('Saving ITEM ID :', this.newItemId);
          console.log('Saving row:', row);
          await list.items.add({
            Title: this.newItemId.toString(),       // Title is required in most lists
            //NameId: 13,
            PFNo: row.pfNo,
            Designation: this.capitalizeWords(row.designation.toString()),
            Rate: row.rate,
            Days: row.days,
            // Total: row.total,
            PersonName: this.capitalizeWords(row.personalname.toString())
          });


        }


        //alert('All rows saved to SharePoint list successfully! --ID:-' + this.newItemId);
        //this.formSaved();

      } catch (error) {
        console.error('Error saving data to SharePoint list:', error);
        alert('Error saving data. Please try again.');
      }
    }
  }
  //   list.items.add({
  //     //Title: this.generateFolioNo(), // Example field,
  //     ImprestDetails: imprestData // Assuming you have a field to store this JSON data
  //   }).then(() => {
  //     alert('Data saved to SharePoint list successfully!');
  //     this.formSaved();
  //   }).catch((error) => {
  //     console.error('Error saving data to SharePoint list:', error);
  //     alert('Error saving data. Please try again.');
  //   });

  //   // TODO: Implement actual saving to SharePoint list
  //   // For now, we'll call formSaved to close the form
  //   alert('Data saved successfully!');
  //   this.formSaved();
  // }
  private handleCancel(): void {
    if (confirm('Are you sure you want to cancel? Any unsaved changes will be lost.')) {
      //this.formClosed();
    }
  }

  private escapeHtml(text: string): string {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
  }

  //

  private numToWords(input: number | string): string {
    // --- Validate input and normalize to string ---
    let numberStr: string;

    if (typeof input === "string") {
      const parsed = parseInt(input, 10);
      if (isNaN(parsed)) return "This is not a valid number";
      numberStr = parsed.toString();
    } else if (typeof input === "number" && isFinite(input)) {
      numberStr = input.toString();
    } else {
      return "This is not a valid number";
    }

    // --- Prepare digits in groups of 3 ---
    const digits = numberStr.split("");
    while (digits.length % 3 !== 0) {
      digits.unshift("0");
    }

    const digitsGroup: string[][] = [];
    const numberOfGroups = digits.length / 3;
    for (let i = 0; i < numberOfGroups; i++) {
      digitsGroup[i] = digits.splice(0, 3);
    }

    // --- Words reference tables ---
    const numTxt = [
      [null, "one", "two", "three", "four", "five", "six", "seven", "eight", "nine"], // hundreds
      [null, "ten", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"], // tens
      [null, "one", "two", "three", "four", "five", "six", "seven", "eight", "nine"], // ones
    ];

    const tenthsDifferent = [
      "ten",
      "eleven",
      "twelve",
      "thirteen",
      "fourteen",
      "fifteen",
      "sixteen",
      "seventeen",
      "eighteen",
      "nineteen",
    ];

    // --- Convert digits to words ---
    for (let j = 0; j < digitsGroup.length; j++) {
      for (let k = 0; k < 3; k++) {
        const currentValue = digitsGroup[j][k];
        const numericValue = parseInt(currentValue, 10);
        digitsGroup[j][k] = numTxt[k][numericValue] ?? "";

        if (k === 0 && numericValue !== 0) {
          digitsGroup[j][k] += " hundred ";
        } else if (k === 1 && numericValue === 1) {
          const onesValue = parseInt(digitsGroup[j][2], 10);
          digitsGroup[j][k] = tenthsDifferent[onesValue];
          digitsGroup[j][2] = "";
        }
      }
    }

    // --- Add grammar and join into group strings ---
    const groupStrings: string[] = [];
    for (let l = 0; l < digitsGroup.length; l++) {
      if (digitsGroup[l][1] && digitsGroup[l][2]) {
        digitsGroup[l][1] += "-";
      }
      groupStrings[l] = digitsGroup[l].filter((e) => e !== null && e !== "").join("");
    }

    // --- Add thousand/million/billion suffixes ---
    const suffixes = [null, "thousand", "million", "billion", "trillion", "quadrillion", "quintillion", "sextillion"];
    if (groupStrings.length > 1) {
      const suffixRange = suffixes.slice(0, groupStrings.length).reverse();
      for (let m = 0; m < groupStrings.length - 1; m++) {
        if (groupStrings[m]) {
          groupStrings[m] += " " + suffixRange[m];
        }
      }
    }

    // --- Final output ---
    const finalText = groupStrings.join(" ").replace(/\s+/g, " ").trim();
    return finalText || "zero";
  }

  ////////////////////////////////////GET FIELDS DATA FROM THE FORM////////////////////////////////////
  private async collectFieldValues(stage: string): Promise<any> {
    const get = (id: string) => (document.getElementById(id) as HTMLInputElement)?.value || '';
    const checked = (id: string) => (document.getElementById(id) as HTMLInputElement)?.checked || false;
    // const isGroupRequestchecked = (document.getElementById('toggleCheckbox') as HTMLInputElement)?.checked || false;
    //const applicantId = parseInt(get('applicantId')) || null;
    const branchDeptId = parseInt(get('branchDept')) || null;
    //alert("Applicant ID inside collectFieldValues: " + applicantId);
    //let userID: number;
    ///////////////////////////////load current user id from 
    // try {
    // ensure the PnP client is initialized on this instance
    if (!this.sp) {
      this.sp = spfi().using(SPFx(this.context));
    }
    //alert("Loading Current User ID inside collectFieldValues...");
    // const currentUser = await this.sp.web.currentUser.select('Id', 'Title', 'Email')();
    //userID = currentUser.Id;
    //alert("Current User ID inside collectFieldValues: " + userID);
    // } catch (error) {
    //  console.error("Error fetching current user:", error);
    // }
    // return '';
    switch (stage) {
      case ImprestStage.Application:
        setTimeout(() => this.attachImprestAmountListener(), 100); // give time for DOM to render
        if (get('personalNumber') === '') {
          alert("Personal Number cannot be empty.");
          throw new Error("Personal Number is required.");
        } if (branchDeptId === null) {
          alert("Please select a valid Directorate from the dropdown.");

          throw new Error("Directorate is required.");
        } if (get('designation') === '') {
          alert("Designation cannot be empty.");
          throw new Error("Designation is required.");
        } if (get('imprest') === '' || parseFloat(get('imprest')) <= 0) {
          alert("Please enter a valid Imprest Amount greater than zero.");
          throw new Error("Valid Imprest Amount is required.");
        }
        if (get('amountInWords') === '') {
          alert("Amount in Words cannot be empty.");

          throw new Error("Amount in Words is required.");
        } if (get('natureOfDuty') === '') {
          alert("Description of Activity cannot be empty.");
          throw new Error("Description of Activity is required.");
        }
        //  if (get('proposedItinerary') === '') {
        //   alert("Proposed Itinerary cannot be empty.");
        //   throw new Error("Proposed Itinerary is required.");
        //} 
        if (get('estimatedDays') === '' || isNaN(parseInt(get('estimatedDays')))) {
          alert("Please enter a valid number for Estimated Days.");
          throw new Error("Valid Estimated Days is required.");
        } if (get('applicantDate') === '') {
          alert("Applicant Date cannot be empty.");
          throw new Error("Applicant Date is required.");
        } if (get('applicantDate') < new Date().toISOString().split('T')[0]) {
          alert("Applicant Date cannot be in the past.");
          throw new Error("Applicant Date cannot be in the past.");
        }
        if (!checked('applicationComplete')) {
          alert("Please confirm that the application is complete by checking the box.");
          throw new Error("Application Complete confirmation is required.");
        }
        //////applicantId from current user
        const currentApplicantUser = await this.sp.web.currentUser.select('Id', 'Title', 'Email')();
        const ensuredApplicantUser = await this.sp.web.ensureUser(currentApplicantUser.Email);
        //const isGroupRequest = this.isGroupRequest; //get('isGroupRequest'); // Added to collectFieldValues
        //console.log("Is Group Request:", isGroupRequest);

        const applicantId = ensuredApplicantUser.Id;
        //alert("Applicant ID inside collectFieldValues after ensuring user: " + applicantId);
        return {
          // ImprestNumber: get('imprestNumber'),
          //Applicant: get('applicant'),
          ApplicantId: applicantId,
          PersonalNumber: get('personalNumber'),
          //BranchDept: get('branchDept'),
          BranchDeptId: branchDeptId, //directorate
          Designation: this.capitalizeWords(get('designation')),
          Ministry: get('ministry'),
          AmountInWords: this.capitalizeWords(get('amountInWords')),
          Imprest: parseFloat(get('imprest')) || 0,
          NatureOfDuty: get('natureOfDuty').charAt(0).toUpperCase() + get('natureOfDuty').slice(1),
          //ProposedItinerary: get('proposedItinerary'),
          EstimatedDays: get('estimatedDays'),
          ApplicantDate: get('applicantDate'),
          ApplicationComplete: checked('applicationComplete'),
          //FinancialYear: get('financialYear')
          IsGroup: checked('toggleCheckbox') // Added to track if it's a group request
        };
      case ImprestStage.HOD_AIE:
        if (get('approvalHOD') === '') {
          alert("Please select an Approval Status before saving.");
          throw new Error("Approval Status is required.");
        } if (get('approvalHOD') === 'Rejected' && get('hodComments').trim() === '') {
          alert("Please provide Reason for Rejection / Comments before saving.");
          throw new Error("Comments are required for Rejection.");
        }
        if (get('approvalHOD') === 'SendBack2User' && get('hodComments').trim() === '') {
          alert("Please provide Comments before sending back to user.");
          throw new Error("Comments are required for Send Back to User.");
        } if (get('approvalHOD') === 'Approved' && get('hodComments').trim() === '') {
          alert("Please provide Comments before approving.");
          throw new Error("Comments are required for Approval.");
        } if (get('hodName') === '') {
          alert("HOD Name cannot be empty.");
          throw new Error("HOD Name is required.");
        } if (get('hodDate') === '') {
          alert("HOD Date cannot be empty.");
          throw new Error("HOD Date is required.");
        }
        try {
          this.validateDateNotPast('hodDate', 'HOD Date');
        } catch (err) {
          alert(err.message);
          throw err;
        } if (!checked('hodReviewed')) {
          alert("Please confirm that you have reviewed by checking the box.");
          throw new Error("HOD Review confirmation is required.");
        }
        //const HoDuserName = this.context.pageContext.user.displayName;
        const hodId = sessionStorage.getItem("currentUserId");
        //const HODNameId = sessionStorage.getItem("currentUserId") ? parseInt(sessionStorage.getItem("currentUserId") || '') : null;
        console.log("HOD Name ID:", hodId);
        //alert("HOD Name ID:" + userID);
        const currentUser = await this.sp.web.currentUser.select('Id', 'Title', 'Email')();
        const ensuredUser = await this.sp.web.ensureUser(currentUser.Email);

        const hodUserId = ensuredUser.Id;
        //const userID= hodId;
        return {
          //HODNameId: HODNameId,
          HODNameId: hodUserId,
          //HODName: currentUser.Title,
          HODDate: get('hodDate'),
          HeadofDepartmentorAIEHolderRevie: checked('hodReviewed'), //previously HeadofDepartmentorAIEHolderReviewed

          ApprovalHOD: get('approvalHOD'),

          HODComments: get('hodComments')
        };

      case ImprestStage.AccountantImprest:
        if (get('imprestAccountant') === '') {

          alert("Accountant Imprest Officer Name cannot be empty.");
          throw new Error("Accountant Imprest Officer Name is required.");
        } if (get('imprestAccountantDate') === '') {
          alert("Review Date cannot be empty.");
          throw new Error("Review Date is required.");
        }
        try {
          this.validateDateNotPast('imprestAccountantDate', 'Review Date');
        } catch (err) {
          alert(err.message);
          throw err;
        } if (!checked('accountantReview')) {
          alert("Please confirm that you have reviewed by checking the box.");
          throw new Error("Accountant Review confirmation is required.");
        }
        //const userNameAccounts = this.context.pageContext.user.displayName;
        const currentUserAccountImprest = await this.sp.web.currentUser.select('Id', 'Title', 'Email')();
        const ensuredUserAI = await this.sp.web.ensureUser(currentUserAccountImprest.Email);

        const AccountanImprestUserId = ensuredUserAI.Id;
        console.log("Accountant Imprest User ID:", AccountanImprestUserId);
        // alert("Accountant Imprest User ID:" + AccountanImprestUserId);
        return {
          ImprestAccountantId: AccountanImprestUserId,
          //ImprestAccountant: userNameAccounts,
          ImprestAccountantDate: get('imprestAccountantDate'),
          FolioNo_x002e_: get('folioNo'),
          Title: get('folioNo'), //Imprest Number
          AccountantImprestReview: checked('accountantReview')
        };

      case ImprestStage.AccountingOfficer: //DAG CS level
        if (get('accountingOfficer') === '') {
          alert("Accounting Officer Name cannot be empty.");
          throw new Error("Accounting Officer Name is required.");
        } if (get('accountingOfficerDate') === '') {
          alert("Date cannot be empty.");
          throw new Error("Date is required.");
        }
        try {
          this.validateDateNotPast('accountingOfficerDate', 'Accounting Officer Date');
        } catch (err) {
          alert(err.message);
          throw err;
        } if (get('accountingApproval') === '') {
          alert("Please select an Approval option before saving.");
          throw new Error("Accounting Approval is required.");
        } if (get('accountingApproval') === 'Reject' && get('AccountingOfficerComments').trim() === '') {
          alert("Please provide Reason for Rejection / Comments before saving.");
          throw new Error("Comments are required for Rejection.");
        } if (!checked('accountingOfficerReview')) {
          alert("Please confirm that you have reviewed by checking the box.");
          throw new Error("Accounting Officer Review confirmation is required.");
        }  //if (get('accountingApproval') === 'Approve' && get('AccountingOfficerComments').trim() === '') {
        //alert("Please provide Comments before approving.");
        // throw new Error("Comments are required for Approval.");
        //}
        //const DAGUserName = this.context.pageContext.user.displayName;
        // const userNameDAG = this.context.pageContext.user.displayName;
        const currentUserDAG = await this.sp.web.currentUser.select('Id', 'Title', 'Email')();
        const ensuredUserDAG = await this.sp.web.ensureUser(currentUserDAG.Email);
        const DAGImprestUserId = ensuredUserDAG.Id;
        return {
          AccountingOfficerId: DAGImprestUserId,
          AccountingOfficerDate: get('accountingOfficerDate'),
          AccountingOfficerApproval: get('accountingApproval'),
          AccountingOfficerReview: checked('accountingOfficerReview'),
          AccountingOfficerComments: get('AccountingOfficerComments')
        };
      case ImprestStage.Collection:
        if (get('imprestHolder') === '') {
          alert("Imprest Holder cannot be empty.");
          throw new Error("Imprest Holder is required.");
        } if (get('receiptDate') === '') {
          alert("Receipt Date cannot be empty.");
          throw new Error("Receipt Date is required.");
        }
        try {
          this.validateDateNotPast('receiptDate', 'Receipt Date');
        } catch (err) {
          alert(err.message);
          throw err;
        } if (get('surrenderDate') === '') {
          alert("Surrender Date cannot be empty.");
          throw new Error("Surrender Date is required.");
        }
        try {
          this.validateDateNotPast('surrenderDate', 'Surrender Date');
        } catch (err) {
          alert(err.message);
          throw err;
        } if (!checked('acknowledgeReceipt')) {
          alert("Please acknowledge receipt by checking the box.");
          throw new Error("Acknowledgement of Receipt is required.");
        }
        const currentUserCollection = await this.sp.web.currentUser.select('Id', 'Title', 'Email')();
        const ensuredUserCollection = await this.sp.web.ensureUser(currentUserCollection.Email);
        const CollectionUserId = ensuredUserCollection.Id;
        return {
          //ImprestHolder: get('imprestHolder'),
          ImprestHolderId: CollectionUserId,
          ReceiptDate: get('receiptDate'),
          SurrenderDate: get('surrenderDate'),
          AcknowledgeReceiptImprest: checked('acknowledgeReceipt')
        };
      default:
        return {};
    }

  }/** Workflow sequence */
  private getNextStage(current: string, updates: any): string {
    const flow = [
      ImprestStage.Application,
      ImprestStage.HOD_AIE,
      ImprestStage.AccountantImprest,
      ImprestStage.AccountingOfficer,
      ImprestStage.Collection,
      ImprestStage.Closed,
      ImprestStage.Rejected
    ];

    const currentIndex = flow.indexOf(current as ImprestStage);
    if (current === ImprestStage.AccountingOfficer && updates.AccountingApproval === 'Reject') {
      return ImprestStage.Rejected;
    }
    if (currentIndex < 0 || currentIndex === flow.length - 1) {
      return current;
    }
    return flow[currentIndex + 1];
  }
  private validateDateNotPast(inputId: string, label: string): void {
    const input = document.getElementById(inputId) as HTMLInputElement;
    const value = input?.value;

    if (!value) {
      throw new Error(`${label} cannot be empty.`);
    }

    const date = new Date(value);
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    date.setHours(0, 0, 0, 0);

    if (date < today) {
      throw new Error(`${label} cannot be earlier than today.`);
    }
  }
  // Capitalizes the first letter of each word in a string
  private capitalizeWords(str: string): string {
    if (!str) return '';
    // Remove extra spaces, split by spaces
    return str
      .trim()                          // remove leading/trailing spaces
      .split(/\s+/)                    // split by one or more spaces
      .map((word: string) => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
      .join(' ');                      // join back with single space
  }







}
