import configparser
import logging
import setup_logger

class Config:
    MAP_SECTION = 'partnerFileToLocalFileColumnMapping'
    LOCAL_DEFAULT_SECTION = 'localFile.defaults'
    LOCAL_MAINSHEET_KEY = 'MainSheet'
    LOCAL_MIDDLE_COL_KEY = 'Middle column'
    LOCAL_MAX_BACKUP_FILES = 'MaxBackupFiles'
    LOCAL_STOCK_COL = 'Stock column'
    MANU_COL_NAME_KEY = 'Manufacturer number column name'
    OE_NUM_COL_NAME_KEY = 'OE number column name'
    PARTNER_DEFAULT_SECTION = 'partnerFile.defaults'
    PARTNER_MAINSHEET_KEY = 'MainSheet'
    PARTNER_CUST_NAME_COL_KEY = 'CustomerNameColumn'
    PARTNER_PARTS_COL_KEY = 'PartsColumn'
    PARTNER_QTY_COL_KEY = 'QuantityColumn'
    PARTNER_CUSTOMER_IGNORE_SECTION = 'partnerFile.customerIgnore'
    PARTNER_PARTS_IGNORE_SECTION = 'partnerFile.partsIgnore'
    PARTNER_PARTS_TO_LOCAL_PARTS_SECTION = 'partnerPartnameToLocalPartnameMapping'

    def __init__(self):
        self.logger = logging.getLogger('merginator.config')
        self.config = configparser.ConfigParser()
        self.nameMap = {}
        self.partnerPartsNameToLocalPartsNameMap = {}
        self.partsIgnoreSet = set()
        self.customerIgnoreSet = set()
        c = self.config.read('config.ini')
        if not c:
            # set default if config file is missing
            self.manufacturerColumnName = 'MANU NO'
            self.oeColumnName = 'O.E NUMBER'
            self.localMainSheet = 'Sheet38'
            self.localMiddleColumnName = 'Total'
            self.localStockColumn = 'Stock'
            self.partnerMainSheet = 'Sheet1'
            self.partnerCustNameCol = 'B'
            self.partnerPartsCol = 'O'
            self.partnerQtyCol = 'Q'
            self.partsIgnoreSet = {'VAT', 'LAKELAND PARCEL'}
            self.customerIgnoreSet = {'Total'}
            self.MaxBackupFiles = 10
        else:
            self.manufacturerColumnName = self.config[self.LOCAL_DEFAULT_SECTION][self.MANU_COL_NAME_KEY]
            self.oeColumnName = self.config[self.LOCAL_DEFAULT_SECTION][self.OE_NUM_COL_NAME_KEY]
            self.localMainSheet = self.config[self.LOCAL_DEFAULT_SECTION][self.LOCAL_MAINSHEET_KEY]
            self.localMiddleColumnName = self.config[self.LOCAL_DEFAULT_SECTION][self.LOCAL_MIDDLE_COL_KEY]
            self.MaxBackupFiles = int(self.config[self.LOCAL_DEFAULT_SECTION][self.LOCAL_MAX_BACKUP_FILES])
            self.localStockColumn = self.config[self.LOCAL_DEFAULT_SECTION][self.LOCAL_STOCK_COL]
            self.partnerMainSheet = self.config[self.PARTNER_DEFAULT_SECTION][self.PARTNER_MAINSHEET_KEY]
            self.partnerCustNameCol = self.config[self.PARTNER_DEFAULT_SECTION][self.PARTNER_CUST_NAME_COL_KEY]
            self.partnerPartsCol = self.config[self.PARTNER_DEFAULT_SECTION][self.PARTNER_PARTS_COL_KEY]
            self.partnerQtyCol = self.config[self.PARTNER_DEFAULT_SECTION][self.PARTNER_QTY_COL_KEY]
            self.nameMap = self.getOptionsValueMap(self.MAP_SECTION)
            self.partnerPartsNameToLocalPartsNameMap = self.getOptionsValueMap(self.PARTNER_PARTS_TO_LOCAL_PARTS_SECTION)
            self.partsIgnoreSet = self.getOptionsValueSet(self.PARTNER_PARTS_IGNORE_SECTION)
            self.customerIgnoreSet = self.getOptionsValueSet(self.PARTNER_CUSTOMER_IGNORE_SECTION)

        #self.logger.info(f'{self.config}')

    def getOptionsValueSet(self, section):
        resultSet = set()
        keys = self.config.options(section)
        for key in keys:
            resultSet.add(self.config[section][key].lower())
        return resultSet

    def getOptionsValueMap(self, section):
        resultMap = {}
        keys = self.config.options(section)
        for key in keys:
            resultMap[key] = self.config[section][key].lower()
        return resultMap

