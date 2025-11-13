import logging
import logging.config

enableCloudLogging = False
if enableCloudLogging:
    LOGGING = None
    exec(open('logzio.conf', 'r').read())
    logging.config.dictConfig(LOGGING)
else:
    logging.basicConfig(level=logging.DEBUG)

logger = logging.getLogger('merginator')


