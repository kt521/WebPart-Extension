  import * as React from 'react';
  import { PrimaryButton, TextField, Dropdown, IDropdownOption, Spinner,Stack,
    } from "@fluentui/react";
  import { SPFI } from "@pnp/sp";
  import "@pnp/sp/webs";
  import "@pnp/sp/lists";
  import "@pnp/sp/items";
  import "@pnp/sp/profiles"
  import { DatePicker, DayOfWeek } from "@fluentui/react";
  import { MSGraphClientV3 } from "@microsoft/sp-http";
  import { WebPartContext } from "@microsoft/sp-webpart-base";





  export interface INewSalesLeadProps {
    sp: SPFI;
      context: WebPartContext;
    onClose?: () => void;
      onLeadAdded: () => void;


  }



  const NewSalesLead : React.FC<INewSalesLeadProps> = ({sp,context,onClose}) => {
    
    const [leadTitle, setLeadTitle] = React.useState<string>("");
    const[ClientName,setClientName]=React.useState<string>("");
      const [loading, setLoading] = React.useState<boolean>(true);
    const [ContactPerson,SetContactPerson] = React.useState<string>("");
    const [Status,setStatus ] = React.useState<string>("");
    const AssignedTo=React.useState<string>("");
    const[Currency,setCurrency]=React.useState<string>("");
    const LeadOwner=React.useState<string>("");
        const [assignedToUsers, setAssignedToUsers] = React.useState<string[]>([]);
  const [leadOwnerUsers, setLeadOwnerUsers] = React.useState<string[]>([]);
      const [followup, setfollowup] = React.useState<any | undefined>(new Date());
      const [Referral,SetReferral]=React.useState<string>("");
      const[Location,SetLocation]=React.useState<string>("");
      const[Country,SetCountry]=React.useState<string>("");
      const[ContactDetails,SetContactDetails]=React.useState<string>("");
  const [Budget, SetBudget] = React.useState<number | undefined>(undefined);
      const[PropBudget,SetPropBudget]=React.useState<number  | undefined>(undefined);
      const[Contractperiod,SetContractperiod]=React.useState<string>("");
  const [users, setUsers] = React.useState<IDropdownOption[]>([]);
  const[DisqualifiedReason,setDisqualifiedReason]=React.useState<string>("");



      
    
    
    const statusoptions: IDropdownOption[] = [
      { key: "New", text: "New" },
      {key:"Follow Up",text:"Follow Up"},
      {key:"Disqualified",text:"Disqualified"},
      {key:"Won",text:"Won"}
    ];
      const isWon = Status === "Won";
      const isDisqualified = Status === "Disqualified";


    const currencyoptions: IDropdownOption[] = [
      { key: "USD", text: "USD" },
      {key:"INR",text:"INR"},
      {key:"GBP",text:"GBP"},
      {key:"AUD",text:"AUD"},
      {key:"SGD",text:"SGD"}
    ];



  React.useEffect(() => {
      const fetchUsers = async () => {
        try {
                  console.log("🟡 context:", context);
          console.log("🟡 msGraphClientFactory:", context?.msGraphClientFactory);

          if (!context?.msGraphClientFactory) {
            console.error("⚠️ context.msGraphClientFactory is undefined!");
            return;
          }
          setLoading(true);
          const graphClient: MSGraphClientV3 = await context.msGraphClientFactory.getClient("3");


          const result = await graphClient
            .api("/users")
            .select("id,displayName,mail,userPrincipalName")
            .top(999)
            .get();

        
          const userOptions: IDropdownOption[] = result.value.map((user: any) => ({
            key: user.id,
            text: user.displayName || user.mail || user.userPrincipalName,
          }));

          setUsers(userOptions);
          console.log("✅ Users fetched:", userOptions);
        } catch (error) {
          console.error("❌ Error fetching users:", error);
        } finally {
          setLoading(false);
        }
      };

      fetchUsers();
    }, [context]);

    const handleAssignedToChange = (_: any, option?: IDropdownOption): void => {
      if (!option) return;
      setAssignedToUsers((prev) =>
        option.selected
          ? [...prev, option.key as string]
          : prev.filter((k) => k !== option.key)
      );
    };

    const handleLeadOwnerChange = (_: any, option?: IDropdownOption): void => {
      if (!option) return;
      setLeadOwnerUsers((prev) =>
        option.selected
          ? [...prev, option.key as string]
          : prev.filter((k) => k !== option.key)
      );
    };
  const ensureUserId = async (emailOrUpn: string): Promise<number> => {
    try {
      const user: any = await sp.web.ensureUser(emailOrUpn); 
      if (user?.data?.Id) return user.data.Id;
      if (user?.Id) return user.Id;
      throw new Error("Unable to get user ID");
    } catch (error) {
      console.error(`❌ Failed to resolve user ${emailOrUpn}:`, error);
      throw error;
    }
  };
 


  const saveSalesLead = async () => {
    
    if (!leadTitle.trim()) {
      alert("Please enter Lead Title.");
      return;
    }
    

    
  if (!ClientName.trim()) {
      alert("Please enter ClientName.");
      return;
    }
    if(!ContactPerson.trim())
    {
      alert("Please enter Contact Person");
      return;
    }
    if(!Status)
    {
      alert("Please Select Status");
      return;
    }
    if(!AssignedTo)
    {
      alert("Please Select Assigned To");
      return;
    }
    if(!Currency)
    {
      alert("Please Select Currency");
      return;
    }
    if(!LeadOwner)
    {
      alert("Please Select Lead Owner");
      return;
    }
    if(!Referral.trim())
    {
      alert("Please enter Referral");
      return;
    }
    if(!Location.trim())
    {
      alert("Please enter Location");
      return;
    }
    if(!Country.trim())
    {
      alert("Please enter Country");
      return;
    }
    if(!ContactDetails.trim())
    {
      alert("Please enter Contact Details");
      return;
    }
    if (isWon && (Budget === undefined || PropBudget === undefined || !Contractperiod.trim())) {
        alert("Please enter all required Won details (Budget, Proposed Budget, Contract Period).");
        return;
      }

      if(isDisqualified && !DisqualifiedReason.trim())
      {
        alert("Please enter Disqualified Reason");
        return;
      }
    

      try {

         const items = await sp.web.lists
      .getByTitle("Sales Leads List")
      .items.select("ID")
      .orderBy("ID", false)
      .top(1)();

    const nextId = items.length > 0 ? items[0].ID + 1 : 1;
    const year = new Date().getFullYear();
    const newLeadCode = `RTL-${year}-${nextId.toString().padStart(3, "0")}`;
        console.log("✅ Generated Lead ID:", newLeadCode);

        const assignedToIds: number[] = [];
  for (const key of assignedToUsers) {
    const graphUser = users.find(u => u.key === key);
    if (graphUser) {
      const spUserId = await ensureUserId(graphUser.text); // using email or UPN
      assignedToIds.push(spUserId);
    }
  }

  const leadOwnerIds: number[] = [];
  for (const key of leadOwnerUsers) {
    const graphUser = users.find(u => u.key === key);
    if (graphUser) {
      const spUserId = await ensureUserId(graphUser.text);
      leadOwnerIds.push(spUserId);
    }
  }
        const payload : any = {
          Title: leadTitle,
          LeadName: ClientName,
          ContactPerson: ContactPerson,
          Status : Status,
        AssignedToId :  assignedToIds ,
        Currency : Currency,
        Lead_x0020_OwnerId:  leadOwnerIds ,
        Follow_x002d_Up : followup,
        Source_x002f_Referral : Referral,
        Location : Location,
        Client_x0020_Country : Country,
        ContactDetails : ContactDetails,
        Budget : Budget,
        Proposed_x0020_Budget : PropBudget,
        Contract_x0020_Period : Contractperiod,
        Lead_x0020_Disqualified_x0020_Re:DisqualifiedReason,
         Lead_x0020_ID: newLeadCode,

        };
        const addresult = await sp.web.lists.getByTitle("Sales Leads List").items.add(payload); 
        console.log("✅ Item added successfully:", addresult);
            if (onClose) onClose();




    setTimeout(() => {
      window.location.reload();
    }, 500);
        setLeadTitle(""); 
        setClientName(""); 
        setStatus(""); 
        setCurrency("");
        SetContactPerson("");
      setAssignedToUsers([]);
      setLeadOwnerUsers([]);
        setfollowup(new Date());
        SetReferral("");
        SetLocation("");
        SetCountry("");
        SetContactDetails("");
        SetBudget(0);
        SetPropBudget(0);
        SetContractperiod("");
        setDisqualifiedReason("");
        console.log("Adding lead to site:", await sp.web.select("Url")());


      } catch (error: any) {
        console.error("❌ Error saving Sales Lead:", error);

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
            label="Lead Title"
            value={leadTitle}
            onChange={(_, val) => setLeadTitle(val || "")}
            styles={{ root: { marginTop: 10 } }}
          /> 
          <TextField
            label="Client Name"
            value={ClientName}
            onChange={(_, val) => setClientName(val || "")}
            styles={{ root: { marginTop: 10 } }}
          />

        <TextField
            label="Contact Person"
            value={ContactPerson}
            onChange={(_, val) => SetContactPerson(val || "")}
            styles={{ root: { marginTop: 10 } }}
          />
          <Dropdown
            label="Status"
            options={statusoptions}
            selectedKey={Status}
            onChange={(_, option) => setStatus(option?.key as string)}
            placeholder="Select Status"
            styles={{ dropdown: { width: "100%", marginTop: 10 } }}
            disabled={isWon || isDisqualified}
          />
            
    { <Dropdown
              label="Assigned To"
              options={users}
              selectedKeys={assignedToUsers}
              onChange={handleAssignedToChange}
              placeholder="Select Assigned to person(s)"
              multiSelect
              styles={{ dropdown: { width: "100%", marginTop: 10 } }}
            /> }
          

        



          
    
    <Dropdown
            label="Currency"
            options={currencyoptions}
            selectedKey={Currency}
            onChange={(_, option) => setCurrency(option?.key as string)}
            placeholder="Select Currency"
            styles={{ dropdown: { width: "100%", marginTop: 10 } }}
          />
    
      <Dropdown
            label="Lead Owner"
            options={users}
            selectedKeys={leadOwnerUsers}
            onChange={handleLeadOwnerChange}
            placeholder="Select Lead Owner(s)"
            multiSelect
            styles={{ dropdown: { width: "100%", marginTop: 10 } }}
          />
            

          {
  <DatePicker
          label="Follow-up Date"
          value={followup}
          onSelectDate={date => setfollowup(date || undefined)}
          firstDayOfWeek={DayOfWeek.Sunday}
          placeholder="Select date"
          styles={{ root: { marginTop: 10, width: "100%" } }}
        />
          }

          <TextField
            label="Source/Referral"
            value={Referral}
            onChange={(_, val) => SetReferral(val || "")}
            styles={{ root: { marginTop: 10 } }}
          />
            <TextField
            label="Client Address"
            value={Location}
            onChange={(_, val) => SetLocation(val || "")}
            styles={{ root: { marginTop: 10 } }}
          />
          <TextField
            label="Client Country"
            value={Country}
            onChange={(_, val) => SetCountry(val || "")}
            styles={{ root: { marginTop: 10 } }}
          />
          
          <TextField
            label="Contact Details"
            value={ContactDetails}
            onChange={(_, val) => SetContactDetails(val || "")}
            styles={{ root: { marginTop: 10 } }}
          />

          <TextField
            label="Closed Budget"
            type='number'
            value={Budget !== undefined ? Budget.toString() : ''}
            onChange={(_, val) => SetBudget(val ? Number(val) : undefined)}
            styles={{ root: { marginTop: 10 } }}
                      disabled={!isWon}

          />

              <TextField
            label="Proposed Budget"
            type='number'
            value={PropBudget !== undefined ? PropBudget.toString() : ''}
            onChange={(_, val) => SetPropBudget(val ? Number(val) : undefined)}
            styles={{ root: { marginTop: 10 } }}
            disabled={!isWon}

          />

          <TextField
            label="Contract Period"
            value={Contractperiod}
            onChange={(_, val) => SetContractperiod(val || "")}
            styles={{ root: { marginTop: 10 } }}
              disabled={!isWon}

          />
           <TextField
            label="Disqualified Reason"
            multiline
            value={DisqualifiedReason}
            onChange={(_, val) => setDisqualifiedReason(val || "")}
            styles={{ root: { marginTop: 10 } }}
              disabled={!isDisqualified}

          />
          
          
    
          <Stack horizontal tokens={{ childrenGap: 10 }} style={{ marginTop: 10 }}>
          <PrimaryButton
            text="Save Leads"
            onClick={saveSalesLead}
            styles={{
              root: {
                background: "#7B4DFF",
                color: "#fff",
                padding: "6px 16px",
                borderRadius: 6,
                fontSize: "13px"
              },
              rootHovered: { background: "#6b3fe0" }
            }}
          />
        </Stack>

        </div>
    
        
      );

  };
  export default NewSalesLead;

