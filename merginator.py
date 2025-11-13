import openpyxl
from openpyxl.styles import Color, PatternFill, Font, Border
from openpyxl.styles import colors
import logging
import shutil
from openpyxl.utils import get_column_letter, column_index_from_string
import pathlib
import datetime
import os
import glob
import pprint
import setup_logger
import config


class Merginator:
    def __init__(self, config):
        self.localxl = None
        self.remotexl = None
        self.lsheetMain = None
        self.lsheetAudit = None
        self.MiddleColumn = None
        self.resultsFile = None
        self.nameToColumnMap = {}
        self.logger = logging.getLogger('merginator.merge')
        self.config = config
        self.processedOrders = {}
        self.unprocessedOrders = {}
        self.missingCustomers = []

    def processOrder(self, customerName, item, qty, remotePartsRow, remotePartsCol):
        cn = self.config.nameMap.get(customerName.lower())
        manufacturerNumber = ''
        if cn:
            print(f'item={cn} => {item} : {qty}')
            customerCol = self.findColumn(1, 1, self.MiddleColumn, cn)
            if customerCol != -1:
                self.nameToColumnMap[cn] = customerCol
                self.logger.info(f"Found column for customer {cn} => '{get_column_letter(customerCol)}'")
                manufacturerNumber = item.split()[0]
                manuCol = self.findColumn(1, self.MiddleColumn + 1, self.lsheetMain.max_column + 1, self.config.manufacturerColumnName)
                self.logger.info(f"Found '{self.config.manufacturerColumnName}' column => '{get_column_letter(manuCol)}'")
                oeCol = self.findColumn(1, self.MiddleColumn + 1, self.lsheetMain.max_column + 1, self.config.oeColumnName)
                self.logger.info(f"Found '{self.config.oeColumnName}' column => '{get_column_letter(oeCol)}'")
                stockCol = self.findColumn(1, self.MiddleColumn - 5, self.MiddleColumn + 5, self.config.localStockColumn)
                self.logger.info(f"Found '{self.config.localStockColumn}' column => '{get_column_letter(stockCol)}'")

                ####### LOCATE PART
                # use the following scheme
                # - Use lookup table self.config.partnerPartsNameToLocalPartsNameMap to search both
                #   - self.config.manufacturerColumnName col
                #   - self.config.oeColumnName col
                # - If above fails do the same for both these columns but use the formula below (remove first letter and
                #   "-" from the search term before searching)
                # use the number AFTER the '-' in the manufacturer part number ...
                searchedCol = manuCol
                if '-' in manufacturerNumber:
                    # remove the first "S" and the first "-" in the part number
                    manufacturerNumberPostHyphen = manufacturerNumber[1:].replace("-","",1)
                else:
                    manufacturerNumberPostHyphen = manufacturerNumber
                partrow = self.findRow(manuCol, 2, self.lsheetMain.max_row, manufacturerNumberPostHyphen)
                self.logger.info(f"row={partrow} : col='{get_column_letter(customerCol)}' ({cn})")
                #self.unprocessedOrders[f"{customerName}:{item}:{qty}"] = f"{partrow}:{get_column_letter(col)}"
                ####### END LOCATE PART

                if customerName not in self.processedOrders:
                    self.processedOrders[customerName] = {}
                if item not in self.processedOrders[customerName]:
                    self.processedOrders[customerName][item] = {}
                self.processedOrders[customerName][item]['remotePartsRow'] = remotePartsRow
                self.processedOrders[customerName][item]['remotePartsCol'] = remotePartsCol
                self.processedOrders[customerName][item]['localPartsRow'] = partrow
                self.processedOrders[customerName][item]['localPartsCol'] = searchedCol
                self.processedOrders[customerName][item]['customerCol'] = customerCol
                self.processedOrders[customerName][item]['quantity'] = qty
                self.processedOrders[customerName][item]['processed'] = False
                self.processedOrders[customerName][item]['stockCol'] = stockCol
                self.processedOrders[customerName][item]['stockValOriginal'] = -1
                self.processedOrders[customerName][item]['stockValAdjusted'] = -1
                if partrow != -1:
                    # TODO: make the changes to the cell at row, col. Use col+1 (next duplicate column)
                    # moke sure the next column is a duplicate and make the changes there ...
                    if self.lsheetMain.cell(1, customerCol).value == self.lsheetMain.cell(1, customerCol + 1).value:
                        val = self.lsheetMain.cell(partrow, customerCol + 1).value
                        self.logger.info(f"PROCESSING row={partrow} ({manufacturerNumber} => {manufacturerNumberPostHyphen}) : col='{get_column_letter(customerCol+1)}' ({cn}) => {val}")
                        #key = f"{customerName}:{item}:{qty}"
                        #self.unprocessedOrders.pop(key, None)
                        #self.processedOrders[key] = f"{partrow}:{get_column_letter(col+1)}:{val}"
                        adjustedStock = -1
                        if self.lsheetMain.cell(partrow, stockCol).value:
                            adjustedStock = self.lsheetMain.cell(partrow, stockCol).value - qty
                        self.processedOrders[customerName][item]['stockValOriginal'] = \
                            self.lsheetMain.cell(partrow, stockCol).value
                        self.processedOrders[customerName][item]['stockValAdjusted'] = adjustedStock
                        self.lsheetMain.cell(partrow, stockCol).value = adjustedStock
                        self.processedOrders[customerName][item]['processed'] = True
                    else:
                        self.logger.debug(f"Failed to find copy column {self.lsheetMain.cell(1, customerCol).value} != {self.lsheetMain.cell(1, customerCol + 1).value}")
                else:
                    self.logger.debug(f"NOT FOUND: row for part {manufacturerNumber}")
            else:
                self.logger.debug(f"NOT FOUND: column for customer {cn}")
        else:
            if customerName not in self.missingCustomers:
                self.missingCustomers.append(customerName)
            #print(f'item={customerName} => {item} : {qty}')


    def merge(self, localFile, remoteFile, auditFile, outputFolder=''):
        # open local file
        self.logger.info(f'local={localFile}, remote={remoteFile}')
        ext = pathlib.Path(localFile).suffix
        basename = pathlib.Path(localFile).stem
        fileext = datetime.datetime.now().strftime("%Y%m%d-%H_%M_%S")
        self.resultsFile = os.fspath(pathlib.PurePath(pathlib.Path(localFile).parent, pathlib.Path(basename + "." + fileext + ext)))
        #shutil.copy2(localFile, tmpfile)
        self.localxl = openpyxl.load_workbook(localFile)
        self.remotexl = openpyxl.load_workbook(remoteFile)
        rsheet = self.remotexl[self.config.partnerMainSheet]
        self.lsheetMain = self.localxl[self.config.localMainSheet]
        self.MiddleColumn = self.findColumn(1, 1, self.lsheetMain.max_column + 1, self.config.localMiddleColumnName)

        customerName = ''
        for r in range(1, rsheet.max_row, 1):
        # for test ... use the following FOR
        #for r in range(1, 20, 1):
            custNameCol = column_index_from_string(self.config.partnerCustNameCol)
            name = rsheet.cell(r, custNameCol).value
            if name is not None and name not in self.config.customerIgnoreSet:
                customerName = name
            #print(f'r={r} => {customerName}')

            partsCol = column_index_from_string(self.config.partnerPartsCol)
            quantityCol = column_index_from_string(self.config.partnerQtyCol)
            if customerName is not None and customerName != '':
                item = rsheet.cell(r, partsCol).value
                qty = rsheet.cell(r, quantityCol).value
                if item is not None and item not in self.config.partsIgnoreSet:
                    self.processOrder(customerName, item, qty, r, partsCol)
        self.logger.info(pprint.pformat(self.processedOrders, sort_dicts=False))
        #self.logger.info(pprint.pformat(self.unprocessedOrders, sort_dicts=False))
        self.createAuditSheet()
        if outputFolder:
            fb = f"{outputFolder}/{basename}.*.{ext}"
        else:
            fb = f"{basename}.*.{ext}"
        self.rotateFiles(fb, self.config.MaxBackupFiles)
        for n in self.missingCustomers:
            self.logger.info(f"{n}")

    def findColumn(self, row, start, end, searchTerm):
        # OPTIMIZATION: keep a MAP of name-to-col, only compute col is we have to
        col = self.nameToColumnMap.get(searchTerm)
        if col is None:
            col = -1
            for i in range(start, end, 1):
                v = self.lsheetMain.cell(row, i).value
                if v and searchTerm.lower() == v.lower():
                    col = i
                    break
            self.nameToColumnMap[searchTerm] = col
        return col

    def findRow(self, col, start, end, searchTerm):
        idx = -1
        for r in range(start, end, 1):
            v = self.lsheetMain.cell(r, col).value
            #print(f"### => {v}")
            if v and not isinstance(v, int) and (searchTerm.lower() in v.lower()):
                idx = r
                break
        return idx

    # only keep latest N files
    def rotateFiles(self, filepattern, maxFiles):
        files = list(filter(os.path.isfile, glob.glob(filepattern)))
        files.sort(key=lambda x: os.path.getmtime(x))
        filesToDelete = files[maxFiles:]
        for f in filesToDelete:
            os.remove(f)

    def createAuditSheet(self):
        # create sheet to store audit information
        auditSheetName = "Audit"
        self.lsheetAudit = self.localxl.create_sheet(auditSheetName, 1)
        redFill = PatternFill(start_color='FFFF0000',
                              end_color='FFFF0000',
                              fill_type='solid')
        customerCol = 1
        for ck, cv in self.processedOrders.items():
            for ik, iv in cv.items():
                print(f"{ck} {ik} {self.processedOrders[ck][ik]}")
                processed = self.processedOrders[ck][ik]['processed']
                remoteRow = self.processedOrders[ck][ik]['remotePartsRow']
                remoteCol = self.processedOrders[ck][ik]['remotePartsCol']
                partsrow = self.processedOrders[ck][ik]['localPartsRow']
                partscol = self.processedOrders[ck][ik]['localPartsCol']
                customerCol = self.processedOrders[ck][ik]['customerCol']
                qty = self.processedOrders[ck][ik]['quantity']
                stockCol = self.processedOrders[ck][ik]['stockCol']
                stockValOriginal = self.processedOrders[ck][ik]['stockValOriginal']
                stockValAdjusted = self.processedOrders[ck][ik]['stockValAdjusted']

                itemCol = remoteCol+1
                quantityCol = remoteCol+2
                processedCol = remoteCol+3
                originalStockCol = remoteCol+4
                adjustedStockCol = remoteCol+5
                self.lsheetAudit.cell(1, remoteCol).value = 'Customer'
                self.lsheetAudit.cell(1, itemCol).value = 'Part'
                self.lsheetAudit.cell(1, quantityCol).value = 'Quantity Purchased'
                self.lsheetAudit.cell(1, processedCol).value = 'Part Found'
                self.lsheetAudit.cell(1, originalStockCol).value = 'Stock'


                self.lsheetAudit.cell(remoteRow, remoteCol).value = ck
                self.lsheetAudit.cell(remoteRow, itemCol).value = ik
                self.lsheetAudit.cell(remoteRow, quantityCol).value = qty
                self.lsheetAudit.cell(remoteRow, processedCol).value = processed
                if processed is False:
                    self.lsheetAudit.cell(remoteRow, itemCol).fill = redFill
                    linkname = "False"
                else:
                    linkname = "True"
                    link = f'{self.resultsFile}#\'{self.config.localMainSheet}\'!{get_column_letter(customerCol)}{partsrow}'
                    #link = f'Sheet38!{get_column_letter(customerCol)}{partsrow}'
                    #self.lsheetAudit.cell(remoteRow, processedCol).hyperlink = link

                # add "processed column" hyperlink -- takes you to the ("parts row": "customer col")
                hyperlink = f'{self.resultsFile}#\'{self.config.localMainSheet}\'!{get_column_letter(customerCol)}{partsrow}'
                self.lsheetAudit.cell(remoteRow, processedCol).value = f'=HYPERLINK("{hyperlink}", {linkname})'
                # hyperlink takes you to (parts row: stock col)
                hyperlink = f'{self.resultsFile}#\'{self.config.localMainSheet}\'!{get_column_letter(stockCol)}{partsrow}'
                self.lsheetAudit.cell(remoteRow, originalStockCol).value = f'=HYPERLINK("{hyperlink}", {stockValOriginal})'
                # hyperlink takes you to (parts row: part # col)
                hyperlink = f'{self.resultsFile}#\'{self.config.localMainSheet}\'!{get_column_letter(partscol)}{partsrow}'
                self.lsheetAudit.cell(remoteRow, itemCol).value = f'=HYPERLINK("{hyperlink}", "{ik}")'

        self.lsheetAudit.column_dimensions[get_column_letter(remoteCol)].width = 50
        self.lsheetAudit.column_dimensions[get_column_letter(itemCol)].width = 50
        self.localxl.save(self.resultsFile)
