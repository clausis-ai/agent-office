import { localDev } from "eve/channels/auth";
import { eveChannel } from "eve/channels/eve";

// Local only: open on localhost for `eve dev`, closed everywhere else.
export default eveChannel({ auth: [localDev()] });
