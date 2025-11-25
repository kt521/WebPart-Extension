import { SPFI } from "@pnp/sp";



    export interface INewSalesLeadProps {
  description?: string;
  isDarkTheme?: boolean;
  environmentMessage?: string;
  hasTeamsContext?: boolean;
  userDisplayName?: string;
  sp?: SPFI;
     onClose?: () => void;
     onLeadAdded?: () => void;


}
