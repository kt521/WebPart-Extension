import * as React from "react";
import { PrimaryButton, Spinner } from "@fluentui/react";
import { SPFI } from "@pnp/sp";
import SalesLeadInteractionPanel from "./SalesLeadInteractionPanel";
import SalesLeadEditPanel from "./SalesLeadEditPanel";
import { WebPartContext } from "@microsoft/sp-webpart-base";



// ✅ These imports are required to extend SPFI with list & item methods
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

interface ISalesLeadListProps {

  sp: SPFI;
  context: WebPartContext;
}
export interface ISalesLeadListRef {
  refreshLeads: () => void;
}

type SPLEadTracker = {
  Id: number;
  Title: string;
  EMail?: string;
};
interface ISalesLead {
  Id: number;
  Title: string;
  LeadName: string;
  ContactPerson: string;
  AssignedTo: SPLEadTracker[];
  Lead_x0020_ID: string;
  Status: string;
  Currency: string;
  Lead_x0020_Owner: SPLEadTracker[];
  Follow_x002d_Up: string;
  Source_x002f_Referral: string;
  Location: string;
  Client_x0020_Country: string;
  ContactDetails: string;
  Budget: number;
  Proposed_x0020_Budget: number;
  Contract_x0020_Period: string;
  Lead_x0020_Disqualified_x0020_Re: string;
}

export const SalesLeadList: React.FC<ISalesLeadListProps> = ({ sp, context }) => {
  const [leads, setLeads] = React.useState<ISalesLead[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [showInteractionPanel, setShowInteractionPanel] = React.useState(false);
  const [selectedLeadTitle, setSelectedLeadTitle] = React.useState<string>("");
  const [showEditPanel, setShowEditPanel] = React.useState(false);
  const [selectedLeadId, setSelectedLeadId] = React.useState<number | null>(null);
  const stripHtml = (html: string) => {
    const div = document.createElement("div");
    div.innerHTML = html;
    return div.textContent || div.innerText || "";
  };

  React.useEffect(() => {
    
    let mounted = true;

    const fetchLeads = async () => {
      setLoading(true);
      try {
        console.log("Current SP base URL:", (await sp.web()).Url);

        const items = await sp.web.lists
          .getByTitle("Sales Leads List")
          .items.select("Lead_x0020_ID", "Id", "Title", "LeadName", "ContactPerson", "Status", "Currency", "AssignedTo/Title",
            "AssignedTo/EMail",
            "AssignedTo/Id", "Lead_x0020_Owner/Title", "Lead_x0020_Owner/EMail", "Lead_x0020_Owner/Id", "Follow_x002d_Up", "Source_x002f_Referral", "Location", "Client_x0020_Country", "ContactDetails", "Budget", "Proposed_x0020_Budget", "Contract_x0020_Period", "Lead_x0020_Disqualified_x0020_Re").expand("AssignedTo", "Lead_x0020_Owner")();
        console.log("Fetched items from Sales Leads List:", items);

        if (mounted) {
          setLeads(items);
        }
      } catch (error) {
        console.error("Error fetching Sales Leads:", error);
        if (mounted) {
          setLeads([]);
        }
      } finally {
        if (mounted) {
          setLoading(false);
        }
      }
    };


    void fetchLeads();

    return () => {
      mounted = false;
    };

  }, [sp]);




  const openInteractionPanel = (leadTitle: string) => {
    setSelectedLeadTitle(leadTitle);
    setShowInteractionPanel(true);
  };

  const closeInteractionPanel = () => {
    setShowInteractionPanel(false);
  };
  const openEditPanel = (leadId: number) => {
    setSelectedLeadId(leadId);
    setShowEditPanel(true);
  };

  const closeEditPanel = () => {
    setShowEditPanel(false);
    setSelectedLeadId(null);
  };
  // Helper function for row colors based on Status
const getRowColor = (status: string, index: number) => {
  if (!status) return index % 2 === 0 ? "#ffffff" : "#faf9f8";

  switch (status.toLowerCase()) {
   case "disqualified":
  return "#ffcccc"; // medium light red (soft pinkish-red)
case "won":
  return "#ccffcc"; // medium light green (pleasant success tone)
case "new":
  return "#cce0ff"; // medium light blue (calm new-lead shade)
case "follow up":
  return "#fff0b3"; // medium light yellow (attention but not harsh)

      
    
    default:
      return index % 2 === 0 ? "#ffffff" : "#faf9f8"; // default alternating colors
  }
};

  if (loading) {
    return <Spinner label="Loading Sales Leads..." />;
  }

  return (
    <>



      <div
        style={{
          width: "100%",
          background: "white",
          borderRadius: 8,
          boxShadow: "0 2px 6px rgba(0,0,0,0.1)",
          padding: 16,
          marginTop: 20,
        }}
      >
        {leads.length === 0 ? (
          <div
            style={{
              textAlign: "center",
              padding: "30px",
              color: "#555",
              fontSize: "16px",
            }}
          >
            No Sales Leads found.
          </div>
        ) : (
          <div style={{ overflowX: "auto" }}>
            <table
              style={{
                width: "100%",
                borderCollapse: "collapse",
                fontFamily: "Segoe UI, sans-serif",
              }}
            >
              <thead>
                <tr
                  style={{
                    background: "#f3f2f1",
                    color: "#323130",
                    textAlign: "left",
                    fontWeight: 600,
                    borderBottom: "2px solid #e1dfdd",
                  }}
                >
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Lead ID</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Title</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Client Name</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Contact Person</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Follow-Up Date</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Status</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Currency</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Assigned To</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Lead Owner</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Source/Referral</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Client Address</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Client Country</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Contact Details</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Budget</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Proposed Budget</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Contract Period</th>
                  <th style={{ padding: "10px 12px", whiteSpace: "nowrap" }}>Disqualified Reason</th>
                  <th style={{ padding: "10px 12px", textAlign: "center" }}>Action</th>
                </tr>
              </thead>

              <tbody>
                {leads.map((lead, index) => (
                  <tr
                    key={lead.Id}
    //                 style={{
    //                   // background: index % 2 === 0 ? "#ffffff" : "#faf9f8",
    //                   // borderBottom: "1px solid #e1dfdd",
    //                   // transition: "background 0.2s",
    //                   background: getRowColor(lead.Status, index),
    // borderBottom: "1px solid #e1dfdd",
    // transition: "background 0.2s",
    //                 }}
                    // onMouseEnter={e =>
                    //   ((e.currentTarget.style.background = "#f5f5f5"))
                    // }
                    // onMouseLeave={e =>
                    // ((e.currentTarget.style.background =
                    //   index % 2 === 0 ? "#ffffff" : "#faf9f8"))
                    // }
                    style={{
    background: getRowColor(lead.Status, index),
    borderBottom: "1px solid #e1dfdd",
    transition: "background 0.2s",
  }}
                  >
                    <td title={lead.Lead_x0020_ID}
                      style={{
                        padding: "10px 12px",
                        maxWidth: "250px",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }
                      }>{lead.Lead_x0020_ID}</td>

                    <td title={lead.Title} // Tooltip on hover
                      style={{
                        padding: "10px 12px",
                        maxWidth: "250px",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }}>{lead.Title}</td>
                    <td title={lead.LeadName}
                      style={{
                        padding: "10px 12px",
                        maxWidth: "250px",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }}>
                      {lead.LeadName || "N/A"}
                    </td>
                    <td title={lead.ContactPerson}
                      style={
                        {
                          padding: "10px 12px",
                          maxWidth: "250px",
                          overflow: "hidden",
                          textOverflow: "ellipsis",
                          whiteSpace: "nowrap",
                        }
                      }>
                      {lead.ContactPerson || "N/A"}
                    </td>
                    <td style={{ padding: "10px 12px" }}>
                      {lead.Follow_x002d_Up
                        ? new Date(lead.Follow_x002d_Up).toLocaleDateString()
                        : "N/A"}
                    </td>
                    <td style={{ padding: "10px 12px" }}>{lead.Status}</td>
                    <td style={{ padding: "10px 12px" }}>{lead.Currency}</td>
                    <td
                      title={
                        lead.AssignedTo?.length
                          ? lead.AssignedTo.map(u => u.Title).join(", ")
                          : "N/A"
                      }
                      style={{
                        padding: "10px 12px",
                        maxWidth: "200px",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }}
                    >
                      {lead.AssignedTo?.length
                        ? lead.AssignedTo.map(u => u.Title).join(", ")
                        : "N/A"}
                    </td>

                    <td
                      title={
                        lead.Lead_x0020_Owner?.length
                          ? lead.Lead_x0020_Owner.map(u => u.Title).join(", ")
                          : "N/A"
                      }
                      style={{
                        padding: "10px 12px",
                        maxWidth: "200px",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }}
                    >
                      {lead.Lead_x0020_Owner?.length
                        ? lead.Lead_x0020_Owner.map(u => u.Title).join(", ")
                        : "N/A"}
                    </td>

                    <td style={{ padding: "10px 12px" }}>
                      {lead.Source_x002f_Referral || "N/A"}
                    </td>
                    <td title={lead.Location} // Tooltip on hover
                      style={{
                        padding: "10px 12px",
                        maxWidth: "250px",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }}>
                      {lead.Location || "N/A"}
                    </td>
                    <td style={{ padding: "10px 12px" }}>
                      {lead.Client_x0020_Country || "N/A"}
                    </td>
                    <td title={lead.ContactDetails} // Tooltip on hover
                      style={{
                        padding: "10px 12px",
                        maxWidth: "250px",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }}>
                      {lead.ContactDetails || "N/A"}
                    </td>
                    <td style={{ padding: "10px 12px" }}>
                      {lead.Budget !== undefined ? lead.Budget : "N/A"}
                    </td>
                    <td style={{ padding: "10px 12px" }}>
                      {lead.Proposed_x0020_Budget !== undefined ? lead.Proposed_x0020_Budget : "N/A"}
                    </td>
                    <td style={{ padding: "10px 12px" }}>
                      {lead.Contract_x0020_Period || "N/A"}
                    </td>
                    <td title={stripHtml(lead.Lead_x0020_Disqualified_x0020_Re)} // Tooltip on hover
                      style={{
                        padding: "10px 12px",
                        maxWidth: "250px",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                      }}>
                      {stripHtml(lead.Lead_x0020_Disqualified_x0020_Re) || "N/A"}
                    </td>

                    <td
                      style={{
                        padding: "10px 12px",
                        textAlign: "center",
                        whiteSpace: "nowrap",
                      }}
                    >
                      <PrimaryButton
                        text="Add Interaction"
                        onClick={() => openInteractionPanel(lead.Title)}
                        styles={{
                          root: {
                            marginRight: 8,
                            height: 32,
                            fontSize: 12,
                            backgroundColor: "#0078d4",
                            color: "#fff",
                            border: "none",
                          },
                          rootHovered: {
                            backgroundColor: "#005a9e",
                          },
                        }}
                      />
                      <PrimaryButton
                        text="Edit Lead"
                        onClick={() => openEditPanel(lead.Id)}
                        styles={{
                          root: {
                            backgroundColor: "green",
                            borderColor: "green",
                            color: "white",
                            height: 32,
                            fontSize: 12,
                          },
                          rootHovered: {
                            backgroundColor: "#0b8e0b",
                            borderColor: "#0b8e0b",
                          },
                        }}
                      />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      <SalesLeadInteractionPanel
        sp={sp}
        context={context}
        isOpen={showInteractionPanel}
        leadTitle={selectedLeadTitle}
        onClose={closeInteractionPanel}

      />
      <SalesLeadEditPanel
        sp={sp}
        context={context}
        isOpen={showEditPanel}
        leadId={selectedLeadId}
        onClose={closeEditPanel}
        onSaveSuccess={() => {
          closeEditPanel();
          window.location.reload();
        }}
      />
    </>

  );

};
