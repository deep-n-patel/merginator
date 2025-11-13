import traceback
import sys
import logging
import setup_logger
import merginator
import config
import UI

logger = logging.getLogger('merginator.main')

try:
    commandLine = False
    c = config.Config()
    m = merginator.Merginator(c)
    if commandLine is False:
        ui = UI.MerginatorUI(c, m.merge)
        ui.Setup()
        ui.Run()
    else:
        m.merge(r'C:\Users\patel\Documents\merginator\SAFI.xlsx',
                r'C:\Users\patel\Documents\merginator\NITIN . 513.xlsx',
                'jj')

except Exception:
    logger.exception(traceback.format_exc())
    # or print(sys.exc_info()[2])

