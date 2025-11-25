
import * as React from "react";
import {
  Panel,
  TextField,
  PrimaryButton,
  DefaultButton,
  Dropdown,
  IDropdownOption,
  DatePicker
} from "@fluentui/react";
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/profiles"
import { MSGraphClientV3 } from "@microsoft/sp-http"; 
import { WebPartContext } from "@microsoft/sp-webpart-base"; 


interface ISalesLeadEditPanelProps {
  sp: SPFI;
   context: WebPartContext;
  isOpen?: boolean;
  onClose: () => void;
  leadId?: number | null;
  onSaveSuccess: () => void;

}

const SalesLeadEditPanel: React.FC<ISalesLeadEditPanelProps> = ({
  sp,
    context,
  isOpen,
  onClose,
  leadId,
  onSaveSuccess,
  
}) => {
  const [leadData, setLeadData] = React.useState<any>(null);
  const [saving, setSaving] = React.useState(false);
  const [users, setUsers] = React.useState<IDropdownOption[]>([]);
  const [leadOwnerUsers, setLeadOwnerUsers] = React.useState<string[]>([]);
   const [assignedToUsers, setAssignedToUsers] = React.useState<string[]>([]);
const [isWon, setIsWon] = React.useState(false);
const [isDisqualified, setIsDisqualified] = React.useState(false);
   // selected owner IDs

   const stripHtml = (html: string) => {
  const div = document.createElement("div");
  div.innerHTML = html;
  return div.textContent || div.innerText || "";
};

  const statusOptions: IDropdownOption[] = [
    { key: "New", text: "New" },
    { key: "Follow Up", text: "Follow Up" },
    { key: "Disqualified", text: "Disqualified" },
    { key: "Won", text: "Won" }
  ];

  const currencyoptions: IDropdownOption[] = [
    { key: "USD", text: "USD" },
    { key: "INR", text: "INR" },
    { key: "GBP", text: "GBP" },
    { key: "AUD", text: "AUD" },
    { key: "SGD", text: "SGD" }
  ];

  // ✅ Fetch lead details
  React.useEffect(() => {
    if (leadId && isOpen) {
      (async () => {
        try {
          const item = await sp.web.lists
            .getByTitle("Sales Leads List")
            .items.getById(leadId)
            .select(
              "Title",
              "LeadName",
              "ContactPerson",
              "Status",
              "Currency",
              "Follow_x002d_Up",
              "Lead_x0020_Owner/Title",
               "Lead_x0020_Owner/EMail",
                             "Lead_x0020_Owner/Id",
              "AssignedTo/Title",
              "AssignedTo/EMail",
                "AssignedTo/Id",
              "Source_x002f_Referral",
              "Location",
              "Client_x0020_Country",
              "ContactDetails",
              "Budget",
              "Proposed_x0020_Budget",
              "Contract_x0020_Period",
              "Lead_x0020_Disqualified_x0020_Re",
              "Lead_x0020_ID"
            )
            .expand("Lead_x0020_Owner","AssignedTo")();

          setLeadData(item);
          if (item.Status === "Won") {
  setIsWon(true);
} else {
  setIsWon(false);
}
if(item.Status==="Disqualified"){

  setIsDisqualified(true);
}else{
  setIsDisqualified(false);
}

          console.log("✅ Lead data fetched:", item);
        } catch (error) {
          console.error("Error fetching lead data:", error);
        }
      })();
    }
  }, [leadId, isOpen]);

  // ✅ Fetch users for dropdown
   React.useEffect(() => {
    const fetchUsers = async () => {
      try {
        console.log("🟡 context:", context);
          console.log("🟡 msGraphClientFactory:", context?.msGraphClientFactory);

        
        if (!context?.msGraphClientFactory) {
          console.error("⚠️ msGraphClientFactory is undefined!");
          return;
        }
        const graphClient: MSGraphClientV3 = await context.msGraphClientFactory.getClient("3");
        const result = await graphClient.api("/users").select("id,displayName,mail,userPrincipalName").top(999).get();

          const userOptions: IDropdownOption[] = result.value.map((user: any) => ({
  key: (user.mail || user.userPrincipalName || "").toLowerCase(),
  text: user.displayName || user.mail || user.userPrincipalName,
}));


        setUsers(userOptions);
                    console.log("✅ Users fetched:", userOptions);
      } catch (error) {
        console.error("Error fetching Microsoft 365 users:", error);
      } finally {
      }
    };


    fetchUsers();
  }, [context]);

  
   React.useEffect(() => {
    if (!leadData || users.length === 0) return;

    // Normalize emails to lowercase to match option keys
    const ownerEmails = (leadData.Lead_x0020_Owner || [])
    .map((o: any) => o.EMail?.toLowerCase())
    .filter(Boolean);

  const assignedEmails = (leadData.AssignedTo || [])
    .map((a: any) => a.EMail?.toLowerCase())
    .filter(Boolean);

  setLeadOwnerUsers(ownerEmails);
  setAssignedToUsers(assignedEmails);
}, [leadData, users]);

  const handleAssignedToChange = (_: any, option?: IDropdownOption): void => {
    if (!option) return;
    setAssignedToUsers(prev =>
      option.selected
        ? Array.from(new Set([...prev, option.key as string]))
        : prev.filter(k => k !== option.key)
    );
  };

  const handleLeadOwnerChange = (_: any, option?: IDropdownOption): void => {
    if (!option) return;
    setLeadOwnerUsers(prev =>
      option.selected
        ? Array.from(new Set([...prev, option.key as string]))
        : prev.filter(k => k !== option.key)
    );
  };


  const handleChange = (field: string, value: any) => {
    setLeadData({ ...leadData, [field]: value });
  };
  const ensureUserId = async (email: string): Promise<number> => {
  const user = await sp.web.ensureUser(email);
  if (user?.Id) return user.Id;
  throw new Error(`Unable to resolve user: ${email}`);
};

  const handleSave = async () => {
    if (!leadId) return;

// Always required fields
if (
  !leadData.Title ||
  !leadData.LeadName ||
  !leadData.ContactPerson ||
  !leadData.Status ||
  !leadData.Currency ||
  !leadData.Follow_x002d_Up ||
  !leadData.Source_x002f_Referral ||
  !leadData.Location ||
  !leadData.Client_x0020_Country ||
  !leadData.ContactDetails 
) {
  alert("⚠️ Please fill in all mandatory fields before saving.");
  return;
}

// ✅ Extra validation only when Status = "Won"
if (leadData.Status === "Won") {
  if (
    !leadData.Budget ||
    isNaN(leadData.Budget) ||
    !leadData.Proposed_x0020_Budget ||
    isNaN(leadData.Proposed_x0020_Budget) ||
    !leadData.Contract_x0020_Period
  ) {
    alert("⚠️ Please fill Budget, Proposed Budget, and Contract Period when Status is 'Won'.");
    return;
  }
}

if (leadData.Status === "Disqualified") {
  if (
    !leadData.Lead_x0020_Disqualified_x0020_Re ||
    leadData.Lead_x0020_Disqualified_x0020_Re.trim() === ""
  ) {
    alert("⚠️ Please provide a Disqualified Reason when Status is 'Disqualified'.");
    return;
  }
}


    setSaving(true);
    try {
     

const assignedToIds: number[] = [];
for (const email of assignedToUsers) {
  const userId = await ensureUserId(email);
  assignedToIds.push(userId);
}

const leadOwnerIds: number[] = [];
for (const email of leadOwnerUsers) {
  const userId = await ensureUserId(email);
  leadOwnerIds.push(userId);
}


      await sp.web.lists
        .getByTitle("Sales Leads List")
        .items.getById(leadId)
        .update({
          Title: leadData.Title,
          LeadName: leadData.LeadName,
          ContactPerson: leadData.ContactPerson,
          Status: leadData.Status,
          Currency: leadData.Currency,
          Follow_x002d_Up: leadData.Follow_x002d_Up,
          Lead_x0020_OwnerId: leadOwnerIds, // ✅ Save selected owners
          Source_x002f_Referral : leadData.Source_x002f_Referral,
          Location : leadData.Location,
          Client_x0020_Country : leadData.Client_x0020_Country,
          ContactDetails : leadData.ContactDetails,
          Budget : leadData.Budget,
          Proposed_x0020_Budget : leadData.Proposed_x0020_Budget,
          Contract_x0020_Period : leadData.Contract_x0020_Period,
          AssignedToId : assignedToIds, // ✅ Save selected assigned to
          Lead_x0020_Disqualified_x0020_Re : leadData.Lead_x0020_Disqualified_x0020_Re,
        });

      alert("Lead updated successfully!");
      console.log("Users:", users);
console.log("AssignedToUsers:", assignedToUsers);
console.log("LeadOwnerUsers:", leadOwnerUsers);
      onSaveSuccess();
      onClose();
    
  }catch (err) {
      console.error("Error updating lead:", err);
      alert("Failed to update lead");
    } finally {
      setSaving(false);
    }
  };

  if (!leadData) return null;

  return (
    <Panel
      isOpen={isOpen}
      onDismiss={onClose}
      headerText="Edit Sales Lead"
      isBlocking={false}
      closeButtonAriaLabel="Close"
    >
      
      <TextField
        label="Title"
        value={leadData.Title || ""}
        onChange={(e, v) => handleChange("Title", v || "")}
      />
      <TextField
        label="Lead Name"
        value={leadData.LeadName || ""}
        onChange={(e, v) => handleChange("LeadName", v || "")}
      />
      <TextField
        label="Contact Person"
        value={leadData.ContactPerson || ""}
        onChange={(e, v) => handleChange("ContactPerson", v || "")}
      />

      <Dropdown
        label="Status"
        options={statusOptions}
        selectedKey={leadData.Status || undefined}
        onChange={(_, option) => {  const selectedStatus = option?.key as string;
    handleChange("Status", selectedStatus);
    setIsWon(selectedStatus === "Won"); 
  setIsDisqualified(selectedStatus === "Disqualified")}}// ✅ Enable fields only when "Won"}}
        placeholder="Select Status"
        styles={{ dropdown: { width: "100%", marginTop: 10 } }}
        disabled={isWon || isDisqualified} 
      />

      <Dropdown
        label="Currency"
        options={currencyoptions}
        selectedKey={leadData.Currency || undefined}
        onChange={(_, option) => handleChange("Currency", option?.key as string)}
        placeholder="Select Currency"
        styles={{ dropdown: { width: "100%", marginTop: 10 } }}
      />
      <Dropdown
        label="Assigned To"
        options={users}
         selectedKeys={assignedToUsers}
          onChange={handleAssignedToChange}
        placeholder="Select Assigned To"
        multiSelect
        styles={{ dropdown: { width: "100%", marginTop: 10 } }}
      />

      <DatePicker
        label="Follow Up Date"
        value={
          leadData.Follow_x002d_Up
            ? new Date(leadData.Follow_x002d_Up)
            : undefined
        }
        onSelectDate={date =>
          handleChange("Follow_x002d_Up", date ? date.toISOString() : "")
        }
        placeholder="Select a date"
        formatDate={date => (date ? date.toLocaleDateString() : "")}
        styles={{ root: { width: "100%", marginTop: 10 } }}
      />

      <Dropdown
        label="Lead Owner"
        options={users}
        selectedKeys={leadOwnerUsers}
         onChange={handleLeadOwnerChange}
        placeholder="Select owner(s)"
        multiSelect
        styles={{ dropdown: { width: "100%", marginTop: 10 } }}
      />

       <TextField
        label="Source/Referral"
        value={leadData.Source_x002f_Referral  || ""}
        onChange={(e, v) => handleChange("Source_x002f_Referral", v || "")}
      />
       <TextField
        label="Client Address"
        value={leadData.Location || ""}
        onChange={(e, v) => handleChange("Location", v || "")}
      />
      <TextField
        label="Client Country"
        value={leadData.Client_x0020_Country  || ""}
        onChange={(e, v) => handleChange("Client_x0020_Country", v || "")}
      />
        <TextField
        label="Contact Details"
        value={leadData.ContactDetails || ""}
        onChange={(e, v) => handleChange("ContactDetails", v || "")}
      />
      <TextField
  label="Closed Budget"
  type="number"
  value={leadData.Budget?.toString() || ""}
  onChange={(e, v) => handleChange("Budget", v ? Number(v) : undefined)}
 disabled={!isWon}/>
<TextField
  label="Proposed Budget"
  type="number"
  value={leadData.Proposed_x0020_Budget?.toString() || ""}
  onChange={(e, v) => handleChange("Proposed_x0020_Budget", v ? Number(v) : undefined)}
    disabled={!isWon}

/>
 <TextField
        label="Contract Period"
        value={leadData.Contract_x0020_Period || ""}
        onChange={(e, v) => handleChange("Contract_x0020_Period", v || "")}
          disabled={!isWon}

      />
      <TextField
        label="Disqualified Reason"
        multiline
        value={stripHtml(leadData.Lead_x0020_Disqualified_x0020_Re || "")}

        onChange={(e, v) => handleChange("Lead_x0020_Disqualified_x0020_Re", v || "")}
          disabled={!isDisqualified}/>

      <div style={{ marginTop: 20 }}>
        <PrimaryButton
          text={saving ? "Saving..." : "Save"}
          onClick={handleSave}
          disabled={saving}
        />
        <DefaultButton
          text="Cancel"
          onClick={onClose}
          style={{ marginLeft: 10 }}
        />
      </div>
    </Panel>
  );
};

export default SalesLeadEditPanel;
