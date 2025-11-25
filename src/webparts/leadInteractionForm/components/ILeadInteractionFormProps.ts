import { SPFI } from "@pnp/sp";

export interface ILeadInteractionFormProps {
  sp?: SPFI; // SPFI instance from web part
  prefillLeadTitle?: string;
  onClose?: () => void;
  isEditMode?: boolean;


  // Add these because web part is passing them
  description?: string;
  isDarkTheme?: boolean;
  environmentMessage?: string;
  hasTeamsContext?: boolean;
  userDisplayName?: string;
}
