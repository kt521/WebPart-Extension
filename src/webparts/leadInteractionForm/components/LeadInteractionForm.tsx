import * as React from "react";
import { PrimaryButton, TextField, Dropdown, IDropdownOption, Spinner } from "@fluentui/react";
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { DatePicker, DayOfWeek } from "@fluentui/react";
import "@pnp/sp/site-users/web";
 import { MSGraphClientV3 } from "@microsoft/sp-http";
  import { WebPartContext } from "@microsoft/sp-webpart-base";




export interface ILeadInteractionFormProps {
  sp: SPFI;
  context?: WebPartContext;//changes for LeadInteractionForm
  prefillLeadTitle?: string;
  onClose?: () => void;
    
}



const LeadInteractionForm: React.FC<ILeadInteractionFormProps> = ({ sp, context,prefillLeadTitle,onClose}) => {
const [selectedLeadId, setSelectedLeadId] = React.useState<string>("");
  const [summary, setSummary] = React.useState<string>("");
  const [leads, setLeads] = React.useState<IDropdownOption[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [interactionDate, setInteractionDate] = React.useState<any | undefined>(new Date());
  const [interactionType, setInteractionType] = React.useState<string>("");
   const [users, setUsers] = React.useState<IDropdownOption[]>([]);
  const [selectedUsers, setSelectedUsers] = React.useState<string[]>([]);
    const [nextfollowup, setnextfollowup] = React.useState<any | undefined>(new Date());
    const [documentLink, setDocumentLink] = React.useState<string>("");
    const [selectedLeadCode, setSelectedLeadCode] = React.useState<string>("");



   const interactionTypeOptions: IDropdownOption[] = [
    { key: "Call", text: "Call" },
    { key: "Email", text: "Email" },
    { key: "Meeting", text: "Meeting" },
    { key: "Whatsapp", text: "Whatsapp" },
    { key: "Other", text: "Other" }
  ];
  


 React.useEffect(() => {
  const fetchLeads = async () => {
    try {
      const items = await sp.web.lists
        .getByTitle("Sales Leads List")
        .items.select("Id", "Title","Lead_x0020_ID")();

      const options: IDropdownOption[] = items.map(item => ({
        key: item.Id.toString(),
        text: item.Title || "",
        data: item.Lead_x0020_ID || ""
      }));

      

      setLeads(options);
     
      // if (prefillLeadTitle) {
      //   const normalizedPrefill = prefillLeadTitle.trim().toLowerCase();
      //   let matchedKey: string | undefined = undefined;

      //   for (let i = 0; i < options.length; i++) {
      //     const optText = (options[i].text || "").toString().trim().toLowerCase();
      //     if (optText === normalizedPrefill) {
      //       matchedKey = options[i].key as string;
      //       break;
      //     }
      //   }
        

      //   if (matchedKey) {
      //     setSelectedLeadId(matchedKey);
      //   }
      // }
        if (prefillLeadTitle) {
        const normalizedPrefill = prefillLeadTitle.trim().toLowerCase();

        const matchedLead = options.find(
          opt => (opt.text || "").trim().toLowerCase() === normalizedPrefill
        );

        if (matchedLead) {
          setSelectedLeadId(matchedLead.key as string); 
          setSelectedLeadCode(matchedLead.data as string); 
        }
      }

      
      
    } catch (error) {
      console.error(error);
    } finally {
      setLoading(false);
    }
  };

  
  void fetchLeads();
}, [sp, prefillLeadTitle]);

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
        const result = await graphClient
          .api("/users")
          .select("id,displayName,mail,userPrincipalName")
          .top(999)
          .get();

        const userOptions: IDropdownOption[] = result.value.map((user: any) => ({
          key: (user.mail || user.userPrincipalName || "").toLowerCase(),
          text: user.displayName || user.mail || user.userPrincipalName,
        }));

        setUsers(userOptions);
        console.log("✅ Users fetched for Interacted By:", userOptions);
      } catch (error) {
        console.error("Error fetching Microsoft 365 users:", error);
      } finally {
        setLoading(false);
      }
    };

    fetchUsers();
  }, [context]);

  const saveInteraction = async () => {
   
  if (!selectedLeadId) {
    alert("Please select a Lead.");
    return;
  }
  

  
 if (!summary.trim()) {
    alert("Please enter Summary / Remarks.");
    return;
  }

 
const leadId = Number(selectedLeadId);
if (!isFinite(leadId) || leadId <= 0) {
  alert("Invalid lead selected.");
  return;
}





    try {
      const interactedByIds: number[] = [];
      for (const email of selectedUsers) {
        const user = await sp.web.ensureUser(email);
        if (user?.Id) interactedByIds.push(user.Id);
      }
      
      const payload : any = {
        Lead_x0020_TitleId: leadId,
        Lead_x0020_ID: selectedLeadCode,
        Summary_x002f_Remarks: summary,
         Lead_x0020_Interaction_x0020_Dat: interactionDate,
         Interaction_x0020_Type : [interactionType],
       Interacted_x0020_ById: interactedByIds,
      Next_x0020_Follow_x002d_up : nextfollowup,
      Documents_x0020_Link_x0020_if_x0 : documentLink ? {Url: documentLink, Description: "Document Link"} : null,
  
      };
      const addresult = await sp.web.lists.getByTitle("Lead Interactions").items.add(payload); 
      console.log("Saving interaction with Interaction_x0020_Type:", [interactionType]); 
      console.log("Lead_x0020_TitleId:", leadId); 
      console.log("✅ Item added successfully:", addresult);



      alert("✅ Interaction saved successfully!"); 
       if (onClose) onClose();
      setInteractionDate(new Date()); 
      setSummary(""); 
      setInteractionType(""); 
      setSelectedUsers([]); 
      setnextfollowup(new Date()); 
      setDocumentLink("");

    } catch (error: any) {
      console.error("❌ Error saving interaction:", error);
      alert(
        `❌ Failed to save interaction: ${
          error?.message || "Unknown error occurred"
        }`
      );
    }
  };

  if (loading) return <Spinner label="Loading leads..." />;

  return (
    <div style={{ maxWidth: 600, padding: 20, background: "#fff", borderRadius: 6, boxShadow: "0 0 5px rgba(0,0,0,0.2)" }}>
      
      <TextField
  label="Lead ID"
  value={selectedLeadCode || "N/A"}
  readOnly
  styles={{
    root: { marginTop: 10 },
    fieldGroup: { background: "#f3f2f1" },
  }}
/>

     
      { <DatePicker
        label=" Lead Interaction Date"
        value={interactionDate}
        onSelectDate={date => setInteractionDate(date || undefined)} 
        firstDayOfWeek={DayOfWeek.Sunday}
        placeholder="Select date"
        styles={{ root: { marginTop: 10, width: "100%" } }}
      /> }

<Dropdown
        label="Interaction Type"
        options={interactionTypeOptions}
        selectedKey={interactionType}
        onChange={(_, option) => setInteractionType(option?.key as string)}
        placeholder="Select Interaction Type"
        styles={{ dropdown: { width: "100%", marginTop: 10 } }}
      />

  <Dropdown
        label="Interacted By"
        options={users}
        selectedKeys={selectedUsers}
        onChange={(_, option) => {
          if (!option) return;
          setSelectedUsers(prev =>
            option.selected
              ? [...prev, option.key as string]
              : prev.filter(k => k !== option.key)
          );
        }}
        placeholder="Select person(s)"
        multiSelect
        styles={{ dropdown: { width: "100%", marginTop: 10 } }}
      />

       { <DatePicker
        label="Next Follow-up Date"
        value={nextfollowup}
        onSelectDate={date => setnextfollowup(date || undefined)} 
        firstDayOfWeek={DayOfWeek.Sunday}
        placeholder="Select date"
        styles={{ root: { marginTop: 10, width: "100%" } }}
      /> }

        <TextField
        label="Documents Link if any:"
        placeholder="https://example.com"
        value={documentLink}
        onChange={(_, val) => setDocumentLink(val || "")}
        styles={{ root: { marginTop: 10 } }}
      />



      <Dropdown
        label="Lead"
        options={leads}
        selectedKey={selectedLeadId} disabled
        onChange={(_, option) => setSelectedLeadId(option?.key as string)}
        placeholder="Select a Lead"
        styles={{ dropdown: { width: "100%" } }}
      />


      <TextField
        label="Summary / Remarks"
        multiline
        rows={4}
        value={summary}
        onChange={(_, val) => setSummary(val || "")}
        styles={{ root: { marginTop: 10 } }}
      />
        

      <PrimaryButton text="Save Interaction" onClick={saveInteraction} style={{ marginTop: 15 }} />
    </div>

    
  );
};
export default LeadInteractionForm;
