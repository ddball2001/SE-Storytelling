import { SPFI, spfi, SPFx as PnPSPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import { WebPartContext } from '@microsoft/sp-webpart-base';

let _sp: SPFI;

// Call once from the web part's onInit with the context; every later call
// (e.g. from a service constructed elsewhere) can omit the argument.
export function getSP(context?: WebPartContext): SPFI {
  if (context) {
    _sp = spfi().using(PnPSPFx(context));
  }
  return _sp;
}
