package invoicing.service.ext;

import invoicing.Helper.ExtSettings;

import java.util.List;

/**
 * Asks the user for the Project EXT / Descr EXT of projects that have no saved mapping yet.
 */
public interface ExtMappingPrompt {

    /**
     * @param missing projects without a saved mapping, pre-filled with what the data already gives.
     *                Implementations edit the entries in place.
     * @return true when the user confirmed the values, false when the dialog was cancelled.
     */
    boolean askMissing(List<ExtSettings.ExtMapping> missing);
}
