import { SPFI, spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

/**
 * Initializes PnPJS with the current SPFx context
 */
let _sp: SPFI | null = null;

export const getSP = (context: any): SPFI => {
  if (_sp === null && context) {
    _sp = spfi().using(SPFx(context));
  }
  return _sp!;
};
