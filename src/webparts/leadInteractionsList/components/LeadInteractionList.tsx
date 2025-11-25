import * as React from "react";
import { SPFI } from "@pnp/sp";
import { Spinner } from "@fluentui/react/lib/Spinner";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

interface ILeadInteractionListProps {
  sp: SPFI;
}

type SPUser = {
  Id: number;
  Title: string;
  EMail?: string;
};


type LookupItem = { Id: number; Title: string };



interface ILeadInteractionItem {
  Id: number;
 Lead_x0020_Title?: LookupItem | LookupItem[];
 Interacted_x0020_By?:  SPUser[];
  Interaction_x0020_Type?: string ;
  Lead_x0020_Interaction_x0020_Dat?: string;
  Next_x0020_Follow_x002d_up?: string;
  Summary_x002f_Remarks?: string;
  Documents_x0020_Link_x0020_if_x0?: string;
}

export const LeadInteractionList: React.FC<ILeadInteractionListProps> = ({ sp }) => {
  const [interactions, setInteractions] = React.useState<ILeadInteractionItem[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);


 

  React.useEffect(() => {
    let mounted = true;

    const fetchInteractions = async () => {
      setLoading(true);
      try {
        const items = await sp.web.lists
  .getByTitle("Lead Interactions")
  .items.select(
    "Id",
  
"Lead_x0020_Title/Id",
    "Lead_x0020_Title/Title",
    
"Interacted_x0020_By/Title",
            "Interacted_x0020_By/EMail",
            "Interacted_x0020_By/Id",
     "Interaction_x0020_Type",     
    "Lead_x0020_Interaction_x0020_Dat",
    "Next_x0020_Follow_x002d_up",
    "Summary_x002f_Remarks",
    "Documents_x0020_Link_x0020_if_x0"
  ).expand("Lead_x0020_Title","Interacted_x0020_By")();
  console.log("Fetched Lead Interactions:", items);


        if (mounted) setInteractions(items);
      } catch (error) {
        console.error("Error fetching Lead Interactions:", error);
        if (mounted) setInteractions([]);
      } finally {
        if (mounted) setLoading(false);
      }
    };

    void fetchInteractions();
    return () => {
      mounted = false;
    };
  }, [sp]);

 
  // ✅ Correct Spinner usage
  if (loading) {
    return <Spinner label="Loading Lead Interactions..." />;
  }

  return (
    <div  style={{ overflowX: "auto", width: "100%" }}>
      {interactions.length === 0 ? (
        <div>No Lead Interactions found.</div>
      ) : (
        <table
          style={{
              width: "100%",           
        minWidth: "2000px",  
            borderCollapse: "collapse",
            background: "#f9f9f9",
          
          }}
        >
          {/* ✅ Table Header */}
          <thead>
            <tr style={{ background: "#eaeaea", textAlign: "left" }}>
            <th style={{ padding: "8px", border: "1px solid #ddd" }}>Lead Title</th>
                <th style={{ padding: "8px", border: "1px solid #ddd" }}>Interacted By</th> 
               <th style={{ padding: "8px", border: "1px solid #ddd" }}>Interaction Type</th>
              <th style={{ padding: "8px", border: "1px solid #ddd" }}>Interaction Date</th>
              <th style={{ padding: "8px", border: "1px solid #ddd" }}>Next Follow-up</th>
              <th style={{ padding: "8px", border: "1px solid #ddd" }}>Summary / Remarks</th>
              <th style={{ padding: "8px", border: "1px solid #ddd" }}>Document Link</th>

            </tr>
          </thead>

          {/* ✅ Table Body */}
          <tbody>
            {interactions.map((item) => (
              <tr key={item.Id} style={{ border: "1px solid #ddd", background: "#fff" }}>
                
<td style={{ padding: "8px", border: "1px solid #ddd" }}>
  {Array.isArray(item.Lead_x0020_Title)
    ? item.Lead_x0020_Title.map(l => l.Title).join(", ")
    : item.Lead_x0020_Title?.Title || "N/A"}
</td>

                
  <td style={{ padding: "8px", border: "1px solid #ddd" }}>
  {item.Interacted_x0020_By?.length
    ? item.Interacted_x0020_By.map(u => u.Title).join(", ")
    : "N/A"}
</td>

<td style={{ padding: "8px", border: "1px solid #ddd" }}>
  {item.Interaction_x0020_Type}
</td>
                <td style={{ padding: "8px", border: "1px solid #ddd" }}>
  {item.Lead_x0020_Interaction_x0020_Dat ? new Date(item.Lead_x0020_Interaction_x0020_Dat).toLocaleString() : "N/A"}
</td>
                <td style={{ padding: "8px", border: "1px solid #ddd" }}>
                  {item.Next_x0020_Follow_x002d_up
                    ? new Date(item.Next_x0020_Follow_x002d_up).toLocaleDateString():"N/A"}
                </td>
                <td style={{ padding: "8px", border: "1px solid #ddd" }}>
                  {item.Summary_x002f_Remarks ? item.Summary_x002f_Remarks.replace(/<[^>]+>/g, ''):""}
                </td>
                <td style={{ padding: "8px", border: "1px solid #ddd" }}>
                  {item.Documents_x0020_Link_x0020_if_x0 ? (
                    <a
                      href={item.Documents_x0020_Link_x0020_if_x0}
                      target="_blank"
                      rel="noopener noreferrer"
                    >
                      View
                    </a>
                  ) : (
                    "N/A"
                  )}
                </td>
              
              </tr>
            ))}
          </tbody>
        </table>
      )}
    </div>
  );
};
