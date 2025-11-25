import * as React from "react";
import { Panel, PanelType } from "@fluentui/react";
import { SPFI } from "@pnp/sp";
import LeadInteractionForm from "../../leadInteractionForm/components/LeadInteractionForm";
import { WebPartContext } from "@microsoft/sp-webpart-base";

interface ISalesLeadInteractionPanelProps {
  sp: SPFI;
  context:WebPartContext;//changes here for LeadInteractionForm
  isOpen?: boolean;
  leadTitle?: string;
  onClose?: () => void;
  onSaveSuccess?: () => void;
}

const SalesLeadInteractionPanel: React.FC<ISalesLeadInteractionPanelProps> = ({
  sp,
  context,//changes here for LeadInteractionForm
  isOpen,
  leadTitle,
  onClose,
}) => {
    
  return (
    <Panel
      isOpen={isOpen}
      onDismiss={onClose}
      headerText={`Add Interaction ${leadTitle ? `for ${leadTitle}` : ""}`}
      type={PanelType.medium}
      closeButtonAriaLabel="Close"
    >
      <LeadInteractionForm
        sp={sp}
        context={context}//changes here for LeadInteractionForm
        prefillLeadTitle={leadTitle}
        onClose={onClose}     
      />
    </Panel>
  );
};

export default SalesLeadInteractionPanel;
