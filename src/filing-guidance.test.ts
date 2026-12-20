import {it,expect} from "vitest";
import {lifecycleResult} from "./index.js";

it.each(["item_folder_exists","item_file_conflict","item_conflict_unresolved","invalid_destination_cross_drive","access_denied_shortcut_binding_required","item_version_changed","provider_throttled"])("gives bounded filing guidance for %s",error=>{
  const result=lifecycleResult("onedrive_metadata_update",{ok:false,error,retryAfterMs:5000}) as any;
  expect(result).toMatchObject({code:error,retryAfterMs:5000});
  expect(result.nextAction.length).toBeLessThan(180);
  expect(result.nextAction).not.toContain("Correct the request");
});
