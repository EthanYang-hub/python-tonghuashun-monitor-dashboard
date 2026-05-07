import datetime
import time
import traceback

from PyQt5 import QtCore, QtGui, QtWidgets
from PyQt5.QtWidgets import QHeaderView, QMessageBox
import HttpBiz
import re
import pandas as pd
import os
import config
import exportExcel as ex
from threading import Thread


class SingleTabContent(object):
    shareCertificateCodeList = []

    def createTabContent(self, scheduler, tabWidget):
        self.tabWidget = tabWidget
        self.scheduler = scheduler
        self.tab_1 = QtWidgets.QWidget()
        self.tab_1.setObjectName("tab_1")
        #  hour='14,15', minute='00,15,30,40,50,55,57'
        scheduler.add_job(self.refresh, 'cron', hour='14,15', minute='00,15,30,40,45,50,57', misfire_grace_time=600, max_instances=50)
        # scheduler.add_job(self.refresh, 'interval', seconds=60, misfire_grace_time=1200, max_instances=50)

        self.fundTable = QtWidgets.QTableWidget(self.tab_1)
        self.fundTable.setGeometry(QtCore.QRect(0, 20, 390, 31))
        font = QtGui.QFont()
        font.setFamily("Arial")
        font.setPointSize(8)
        self.fundTable.setFont(font)
        self.fundTable.setStyleSheet("color:black;\n"
                                     "background-color: rgb(255, 255, 255);")
        self.fundTable.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.fundTable.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.fundTable.setSizeAdjustPolicy(QtWidgets.QAbstractScrollArea.AdjustIgnored)
        self.fundTable.setWordWrap(True)
        self.fundTable.setObjectName("fundTable")
        self.fundTable.setColumnCount(2)
        self.fundTable.setRowCount(2)

        item = QtWidgets.QTableWidgetItem()
        brush = QtGui.QBrush(QtGui.QColor(255, 255, 255))
        brush.setStyle(QtCore.Qt.SolidPattern)
        item.setBackground(brush)
        brush = QtGui.QBrush(QtGui.QColor(0, 0, 0))
        brush.setStyle(QtCore.Qt.NoBrush)
        item.setForeground(brush)
        item.setFlags(QtCore.Qt.NoItemFlags)
        item.setTextAlignment(QtCore.Qt.AlignCenter)
        self.fundTable.setItem(0, 0, item)
        item = QtWidgets.QTableWidgetItem()
        brush = QtGui.QBrush(QtGui.QColor(255, 230, 153))
        brush.setStyle(QtCore.Qt.SolidPattern)
        item.setBackground(brush)
        item.setFlags(QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsEditable | QtCore.Qt.ItemIsEnabled)
        self.fundTable.setItem(0, 1, item)
        item = QtWidgets.QTableWidgetItem()
        font = QtGui.QFont()
        font.setBold(True)
        font.setWeight(75)
        item.setFont(font)
        brush = QtGui.QBrush(QtGui.QColor(255, 255, 255))
        brush.setStyle(QtCore.Qt.SolidPattern)
        item.setBackground(brush)
        item.setFlags(QtCore.Qt.NoItemFlags)
        item.setTextAlignment(QtCore.Qt.AlignCenter)
        self.fundTable.setItem(1, 0, item)
        item = QtWidgets.QTableWidgetItem()
        font = QtGui.QFont()
        font.setBold(True)
        font.setWeight(75)
        item.setFont(font)
        brush = QtGui.QBrush(QtGui.QColor(189, 215, 238))
        brush.setStyle(QtCore.Qt.SolidPattern)
        item.setBackground(brush)
        item.setFlags(QtCore.Qt.NoItemFlags)
        self.fundTable.setItem(1, 1, item)
        self.fundTable.horizontalHeader().setVisible(False)
        self.fundTable.horizontalHeader().setCascadingSectionResizes(True)
        # self.fundTable.horizontalHeader().setDefaultSectionSize(165)
        self.fundTable.verticalHeader().setVisible(False)
        self.fundTable.verticalHeader().setHighlightSections(True)
        self.fundTable.verticalHeader().setMinimumSectionSize(15)
        self.fundTable.verticalHeader().setDefaultSectionSize(16)
        self.fundTable.verticalHeader().setSectionResizeMode(QHeaderView.Custom)

        # self code=======================
        self.fundTable.setColumnWidth(0, 100)
        self.fundTable.setColumnWidth(1, 290)
        self.fundTable.verticalScrollBar().setDisabled(True)
        self.fundTable.horizontalScrollBar().setDisabled(True)

        self.shareCertificateCode = QtWidgets.QLineEdit(self.tab_1)
        self.shareCertificateCode.setGeometry(QtCore.QRect(100, 20, 290, 16))
        self.shareCertificateCode.setStyleSheet("border:none;background-color: rgb(255, 230, 153);")

        self.signelRefreshBtn = QtWidgets.QPushButton(self.tab_1)
        self.signelRefreshBtn.setGeometry(QtCore.QRect(890, 20, 75, 31))
        self.signelRefreshBtn.setCursor(QtGui.QCursor(QtCore.Qt.PointingHandCursor))
        self.signelRefreshBtn.setStyleSheet('''
                background-color: rgb(142, 169, 219);
                border-radius:5px;
        ''')
        self.signelRefreshBtn.setObjectName("signelRefreshBtn")

        self.signelExportBtn = QtWidgets.QPushButton(self.tab_1)
        self.signelExportBtn.setGeometry(QtCore.QRect(1015, 20, 75, 31))
        self.signelExportBtn.setCursor(QtGui.QCursor(QtCore.Qt.PointingHandCursor))
        self.signelExportBtn.setStyleSheet('''
                background-color: rgb(146, 208, 80);
                border-radius:5px;
        ''')
        self.signelExportBtn.setObjectName("signelExportBtn")
        self.signelExportBtn.setText('导出')

        self.checkRefreshStatus()

        self.shareCertificateTable = QtWidgets.QTableWidget(self.tab_1)
        self.shareCertificateTable.setGeometry(QtCore.QRect(0, 80, 331, 192))
        font = QtGui.QFont()
        font.setFamily("Arial")
        font.setPointSize(8)
        self.shareCertificateTable.setFont(font)
        self.shareCertificateTable.setStyleSheet("background-color: rgb(255, 242, 204);\n"
                                                 "color:black;\n"
                                                 "border:none;\n"
                                                 # "border-bottom:1px solid lightgray;"
                                                 )
        self.shareCertificateTable.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.shareCertificateTable.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.shareCertificateTable.setSelectionMode(QtWidgets.QAbstractItemView.NoSelection)
        self.shareCertificateTable.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        self.shareCertificateTable.setObjectName("shareCertificateTable")
        self.shareCertificateTable.setColumnCount(3)
        self.shareCertificateTable.setRowCount(11)

        item = QtWidgets.QTableWidgetItem()
        item.setTextAlignment(QtCore.Qt.AlignCenter)
        brush = QtGui.QBrush(QtGui.QColor(255, 255, 255))
        brush.setStyle(QtCore.Qt.SolidPattern)
        item.setBackground(brush)
        item.setFlags(
            QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
        self.shareCertificateTable.setItem(0, 0, item)
        item = QtWidgets.QTableWidgetItem()
        item.setTextAlignment(QtCore.Qt.AlignCenter)
        brush4 = QtGui.QBrush(QtGui.QColor(255, 242, 204))  # 米黄
        brush4.setStyle(QtCore.Qt.SolidPattern)
        item.setBackground(brush4)
        item.setFlags(
            QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
        self.shareCertificateTable.setItem(0, 1, item)
        item = QtWidgets.QTableWidgetItem()
        item.setTextAlignment(QtCore.Qt.AlignCenter)
        brush = QtGui.QBrush(QtGui.QColor(255, 255, 255))
        brush.setStyle(QtCore.Qt.SolidPattern)
        item.setBackground(brush)
        item.setFlags(
            QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
        self.shareCertificateTable.setItem(0, 2, item)

        for i in range(1, 11):
            for j in range(3):
                item = QtWidgets.QTableWidgetItem()
                item.setTextAlignment(QtCore.Qt.AlignCenter)
                brush4 = QtGui.QBrush(QtGui.QColor(255, 242, 204))  # 米黄
                brush4.setStyle(QtCore.Qt.SolidPattern)
                item.setBackground(brush4)
                item.setFlags(
                    QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
                self.shareCertificateTable.setItem(i, j, item)

        self.shareCertificateTable.horizontalHeader().setVisible(False)
        self.shareCertificateTable.horizontalHeader().setDefaultSectionSize(110)
        self.shareCertificateTable.verticalHeader().setVisible(False)
        self.shareCertificateTable.verticalHeader().setMinimumSectionSize(16)
        self.shareCertificateTable.verticalHeader().setDefaultSectionSize(16)

        # self code=======================
        self.shareCertificateTable.setColumnWidth(0, 100)
        self.shareCertificateTable.setColumnWidth(1, 118)
        self.shareCertificateTable.setColumnWidth(2, 112)
        self.shareCertificateTable.setRowHeight(0, 32)
        self.shareCertificateTable.verticalScrollBar().setDisabled(True)
        self.shareCertificateTable.horizontalScrollBar().setDisabled(True)

        self.shareCertificateDetailTable = QtWidgets.QTableWidget(self.tab_1)
        self.shareCertificateDetailTable.setGeometry(QtCore.QRect(330, 80, 761, 192))
        font = QtGui.QFont()
        font.setFamily("Arial")
        font.setPointSize(8)
        self.shareCertificateDetailTable.setFont(font)
        self.shareCertificateDetailTable.setStyleSheet("border:none;\n"
                                                       "background-color: rgb(255, 242, 204);\n"
                                                       # "border-bottom:1px solid lightgray;"
                                                       )
        self.shareCertificateDetailTable.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.shareCertificateDetailTable.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.shareCertificateDetailTable.setSelectionMode(QtWidgets.QAbstractItemView.NoSelection)
        self.shareCertificateDetailTable.setShowGrid(True)
        self.shareCertificateDetailTable.setObjectName("shareCertificateDetailTable")
        self.shareCertificateDetailTable.setColumnCount(10)
        self.shareCertificateDetailTable.setRowCount(12)

        item = QtWidgets.QTableWidgetItem()
        item.setFlags(
            QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
        item.setTextAlignment(QtCore.Qt.AlignCenter)
        font = QtGui.QFont()
        font.setPointSize(8)
        font.setBold(True)
        font.setWeight(75)
        item.setFont(font)
        brush4 = QtGui.QBrush(QtGui.QColor(255, 242, 204))  # 米黄
        brush4.setStyle(QtCore.Qt.SolidPattern)
        item.setBackground(brush4)
        self.shareCertificateDetailTable.setItem(0, 0, item)
        self.shareCertificateDetailTable.setSpan(0, 0, 1, 10)

        brush = QtGui.QBrush(QtGui.QColor(255, 255, 255))
        brush.setStyle(QtCore.Qt.SolidPattern)
        for i in range(10):
            item = QtWidgets.QTableWidgetItem()
            item.setTextAlignment(QtCore.Qt.AlignCenter)
            item.setFlags(
                QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
            item.setBackground(brush)
            self.shareCertificateDetailTable.setItem(1, i, item)

        for i in range(2, 12):
            for j in range(10):
                item = QtWidgets.QTableWidgetItem()
                item.setTextAlignment(QtCore.Qt.AlignCenter)
                font = QtGui.QFont()
                font.setPointSize(8)
                item.setFont(font)
                item.setFlags(
                    QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
                brush4 = QtGui.QBrush(QtGui.QColor(255, 242, 204))  # 米黄
                brush4.setStyle(QtCore.Qt.SolidPattern)
                item.setBackground(brush4)
                self.shareCertificateDetailTable.setItem(i, j, item)

        self.shareCertificateDetailTable.horizontalHeader().setVisible(False)
        # self.shareCertificateDetailTable.horizontalHeader().setDefaultSectionSize(76)
        self.shareCertificateDetailTable.verticalHeader().setVisible(False)
        self.shareCertificateDetailTable.verticalHeader().setHighlightSections(False)
        self.shareCertificateDetailTable.verticalHeader().setMinimumSectionSize(16)
        self.shareCertificateDetailTable.verticalHeader().setDefaultSectionSize(16)

        # self code======================= 761 10 76  560+130+100 790-40
        self.shareCertificateDetailTable.setColumnWidth(0, 60)
        self.shareCertificateDetailTable.setColumnWidth(1, 130)
        self.shareCertificateDetailTable.setColumnWidth(2, 60)
        self.shareCertificateDetailTable.setColumnWidth(3, 100)
        self.shareCertificateDetailTable.setColumnWidth(4, 70)
        self.shareCertificateDetailTable.setColumnWidth(5, 65)
        self.shareCertificateDetailTable.setColumnWidth(6, 66)
        self.shareCertificateDetailTable.setColumnWidth(7, 70)
        self.shareCertificateDetailTable.setColumnWidth(8, 70)
        self.shareCertificateDetailTable.setColumnWidth(9, 70)
        self.shareCertificateDetailTable.verticalScrollBar().setDisabled(True)
        self.shareCertificateDetailTable.horizontalScrollBar().setDisabled(True)

        self.jobTimeTable = QtWidgets.QTableWidget(self.tab_1)
        self.jobTimeTable.setGeometry(QtCore.QRect(0, 272, 218, 128))
        font = QtGui.QFont()
        font.setFamily("Arial")
        font.setPointSize(8)
        self.jobTimeTable.setFont(font)
        self.jobTimeTable.setStyleSheet("background-color: rgb(255, 242, 204);\n"
                                        "color:black;\n"
                                        "gridline-color: lightgray;\n")
        self.jobTimeTable.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.jobTimeTable.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.jobTimeTable.setAutoScroll(False)
        self.jobTimeTable.setTabKeyNavigation(False)
        self.jobTimeTable.setProperty("showDropIndicator", False)
        self.jobTimeTable.setDragDropOverwriteMode(False)
        self.jobTimeTable.setSelectionMode(QtWidgets.QAbstractItemView.NoSelection)
        self.jobTimeTable.setShowGrid(True)
        self.jobTimeTable.setGridStyle(QtCore.Qt.SolidLine)
        self.jobTimeTable.setWordWrap(False)
        self.jobTimeTable.setCornerButtonEnabled(False)
        self.jobTimeTable.setObjectName("jobTimeTable")
        self.jobTimeTable.setColumnCount(1)
        self.jobTimeTable.setRowCount(8)

        brush4 = QtGui.QBrush(QtGui.QColor(255, 242, 204))  # 米黄
        brush4.setStyle(QtCore.Qt.SolidPattern)
        for i in range(7):
            item = QtWidgets.QTableWidgetItem()
            item.setTextAlignment(QtCore.Qt.AlignCenter)
            item.setBackground(brush4)
            item.setFlags(QtCore.Qt.ItemIsEnabled)
            self.jobTimeTable.setItem(i, 0, item)
        self.jobTimeTable.setSpan(6, 0, 2, 1)

        self.jobTimeTable.horizontalHeader().setVisible(False)
        # self.jobTimeTable.horizontalHeader().setDefaultSectionSize(200)
        self.jobTimeTable.horizontalHeader().setHighlightSections(False)
        self.jobTimeTable.verticalHeader().setVisible(False)
        self.jobTimeTable.verticalHeader().setHighlightSections(False)
        self.jobTimeTable.verticalHeader().setMinimumSectionSize(16)
        self.jobTimeTable.verticalHeader().setDefaultSectionSize(16)

        # self code=======================
        self.jobTimeTable.setColumnWidth(0, 218)
        self.jobTimeTable.verticalScrollBar().setDisabled(True)
        self.jobTimeTable.horizontalScrollBar().setDisabled(True)

        self.eachTimeInfoTable = QtWidgets.QTableWidget(self.tab_1)
        self.eachTimeInfoTable.setGeometry(QtCore.QRect(217, 272, 874, 128))
        font = QtGui.QFont()
        font.setFamily("Arial")
        font.setPointSize(8)
        self.eachTimeInfoTable.setFont(font)
        self.eachTimeInfoTable.setStyleSheet("background-color: rgb(255, 242, 204);\n"
                                             )
        self.eachTimeInfoTable.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.eachTimeInfoTable.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.eachTimeInfoTable.setAutoScroll(False)
        self.eachTimeInfoTable.setSelectionMode(QtWidgets.QAbstractItemView.NoSelection)
        self.eachTimeInfoTable.setColumnCount(2)
        self.eachTimeInfoTable.setObjectName("eachTimeInfoTable")
        self.eachTimeInfoTable.setRowCount(8)

        brush1 = QtGui.QBrush(QtGui.QColor(255, 255, 255))  # 白色
        brush1.setStyle(QtCore.Qt.SolidPattern)
        brush2 = QtGui.QBrush(QtGui.QColor(255, 242, 204))  # 米黄
        brush2.setStyle(QtCore.Qt.SolidPattern)
        brush5 = QtGui.QBrush(QtGui.QColor(217, 217, 217))  # 浅灰
        brush5.setStyle(QtCore.Qt.SolidPattern)

        for i in range(8):
            item = QtWidgets.QTableWidgetItem()
            item.setTextAlignment(QtCore.Qt.AlignCenter)
            item.setBackground(brush1)
            item.setFlags(
                QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
            self.eachTimeInfoTable.setItem(i, 0, item)
            item = QtWidgets.QTableWidgetItem()
            item.setTextAlignment(QtCore.Qt.AlignCenter)
            if i == 7:
                item.setBackground(brush5)
            else:
                item.setBackground(brush2)
            item.setFlags(
                QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
            self.eachTimeInfoTable.setItem(i, 1, item)

        self.eachTimeInfoTable.horizontalHeader().setVisible(False)
        # self.eachTimeInfoTable.horizontalHeader().setDefaultSectionSize(500)
        self.eachTimeInfoTable.horizontalHeader().setHighlightSections(False)
        self.eachTimeInfoTable.verticalHeader().setVisible(False)
        self.eachTimeInfoTable.verticalHeader().setHighlightSections(False)
        self.eachTimeInfoTable.verticalHeader().setMinimumSectionSize(16)
        self.eachTimeInfoTable.verticalHeader().setDefaultSectionSize(16)

        # self code=======================
        self.eachTimeInfoTable.setColumnWidth(0, 113)
        self.eachTimeInfoTable.setColumnWidth(1, 761)
        self.eachTimeInfoTable.verticalScrollBar().setDisabled(True)
        self.eachTimeInfoTable.horizontalScrollBar().setDisabled(True)

        self.historyTable = QtWidgets.QTableWidget(self.tab_1)
        self.historyTable.setGeometry(QtCore.QRect(0, 400, 1091, 112))
        font = QtGui.QFont()
        font.setFamily("Arial")
        font.setPointSize(8)
        self.historyTable.setFont(font)
        self.historyTable.setStyleSheet("background-color: rgb(255, 255, 255);\n"
                                        "gridline-color: lightgray;\n"
                                        "border:none;\n"
                                        # "border-top:1px solid lightgray;\n"
                                        "")
        self.historyTable.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.historyTable.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self.historyTable.setAutoScroll(False)
        self.historyTable.setSelectionMode(QtWidgets.QAbstractItemView.NoSelection)
        self.historyTable.setRowCount(7)
        self.historyTable.setColumnCount(6)
        self.historyTable.setObjectName("historyTable")

        brush = QtGui.QBrush(QtGui.QColor(217, 217, 217))  # 浅灰
        brush.setStyle(QtCore.Qt.SolidPattern)
        brush4 = QtGui.QBrush(QtGui.QColor(255, 255, 255))
        brush4.setStyle(QtCore.Qt.SolidPattern)

        for i in range(7):
            for j in range(6):
                item = QtWidgets.QTableWidgetItem()
                item.setTextAlignment(QtCore.Qt.AlignCenter)
                if i > 0 and j > 0:
                    item.setBackground(brush)
                else:
                    item.setBackground(brush4)
                item.setFlags(
                    QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsDragEnabled | QtCore.Qt.ItemIsDropEnabled | QtCore.Qt.ItemIsUserCheckable | QtCore.Qt.ItemIsEnabled)
                self.historyTable.setItem(i, j, item)

        self.historyTable.horizontalHeader().setVisible(False)
        # self.historyTable.horizontalHeader().setDefaultSectionSize(183)
        self.historyTable.verticalHeader().setVisible(False)
        self.historyTable.verticalHeader().setMinimumSectionSize(16)
        self.historyTable.verticalHeader().setDefaultSectionSize(16)

        # self code=======================
        self.historyTable.setColumnWidth(0, 330)
        self.historyTable.setColumnWidth(1, 153)
        self.historyTable.setColumnWidth(2, 152)
        self.historyTable.setColumnWidth(3, 152)
        self.historyTable.setColumnWidth(4, 152)
        self.historyTable.setColumnWidth(5, 152)

        self.historyTable.verticalScrollBar().setDisabled(True)
        self.historyTable.horizontalScrollBar().setDisabled(True)

        self.tabWidget.addTab(self.tab_1, "新页")

        self.retranslateUi()
        self.initJobColor()
        self.initHistoryDatas()
        self.addEvent()
        self.scheduler.add_job(self.checkRefreshStatus, 'interval', seconds=60, misfire_grace_time=600)

    def retranslateUi(self):
        _translate = QtCore.QCoreApplication.translate
        __sortingEnabled = self.fundTable.isSortingEnabled()
        self.fundTable.setSortingEnabled(False)
        item = self.fundTable.item(0, 0)
        item.setText(_translate("MainWindow", "基金编号"))
        item = self.fundTable.item(0, 1)
        item.setText(_translate("MainWindow", "013080"))
        item = self.fundTable.item(1, 0)
        item.setText(_translate("MainWindow", "名称"))
        item = self.fundTable.item(1, 1)
        item.setText(_translate("MainWindow", ""))
        self.fundTable.setSortingEnabled(__sortingEnabled)
        self.signelRefreshBtn.setText(_translate("MainWindow", "刷新"))

        __sortingEnabled = self.shareCertificateTable.isSortingEnabled()
        self.shareCertificateTable.setSortingEnabled(False)
        item = self.shareCertificateTable.item(0, 0)
        item.setText(_translate("MainWindow", "股票编号"))
        item = self.shareCertificateTable.item(0, 1)
        item.setText(_translate("MainWindow", "重仓占比(0%)"))
        item = self.shareCertificateTable.item(0, 2)
        item.setText(_translate("MainWindow", "重仓股"))
        self.shareCertificateTable.setSortingEnabled(__sortingEnabled)

        __sortingEnabled = self.shareCertificateDetailTable.isSortingEnabled()
        self.shareCertificateDetailTable.setSortingEnabled(False)
        item = self.shareCertificateDetailTable.item(1, 0)
        item.setText(_translate("MainWindow", "涨幅"))
        item = self.shareCertificateDetailTable.item(1, 1)
        item.setText(_translate("MainWindow", "资金主力净流入(万元）"))
        item = self.shareCertificateDetailTable.item(1, 2)
        item.setText(_translate("MainWindow", "振幅"))
        item = self.shareCertificateDetailTable.item(1, 3)
        item.setText(_translate("MainWindow", "成交量总手(万手)"))
        item = self.shareCertificateDetailTable.item(1, 4)
        item.setText(_translate("MainWindow", "成交额(亿)"))
        item = self.shareCertificateDetailTable.item(1, 5)
        item.setText(_translate("MainWindow", "量比"))
        item = self.shareCertificateDetailTable.item(1, 6)
        item.setText(_translate("MainWindow", "委比"))
        item = self.shareCertificateDetailTable.item(1, 7)
        item.setText(_translate("MainWindow", "换手率"))
        item = self.shareCertificateDetailTable.item(1, 8)
        item.setText(_translate("MainWindow", "内盘"))
        item = self.shareCertificateDetailTable.item(1, 9)
        item.setText(_translate("MainWindow", "外盘"))
        self.shareCertificateDetailTable.setSortingEnabled(__sortingEnabled)

        __sortingEnabled = self.jobTimeTable.isSortingEnabled()
        self.jobTimeTable.setSortingEnabled(False)
        item = self.jobTimeTable.item(0, 0)
        item.setText(_translate("MainWindow", "14:00"))
        item = self.jobTimeTable.item(1, 0)
        item.setText(_translate("MainWindow", "14:15"))
        item = self.jobTimeTable.item(2, 0)
        item.setText(_translate("MainWindow", "14:30"))
        item = self.jobTimeTable.item(3, 0)
        item.setText(_translate("MainWindow", "14:40"))
        item = self.jobTimeTable.item(4, 0)
        item.setText(_translate("MainWindow", "14:50"))
        item = self.jobTimeTable.item(5, 0)
        item.setText(_translate("MainWindow", "14:57"))
        item = self.jobTimeTable.item(6, 0)
        item.setText(_translate("MainWindow", "15:00-次日8:00\n" + "落地值"))
        self.jobTimeTable.setSortingEnabled(__sortingEnabled)

        __sortingEnabled = self.eachTimeInfoTable.isSortingEnabled()
        self.eachTimeInfoTable.setSortingEnabled(False)
        item = self.eachTimeInfoTable.item(0, 0)
        item.setText(_translate("MainWindow", "基金实时估净值"))
        item = self.eachTimeInfoTable.item(1, 0)
        item.setText(_translate("MainWindow", "基金实时估涨幅"))
        item = self.eachTimeInfoTable.item(2, 0)
        item.setText(_translate("MainWindow", "实时加权估涨幅"))
        item = self.eachTimeInfoTable.item(3, 0)
        item.setText(_translate("MainWindow", "主力净流入总和"))
        item = self.eachTimeInfoTable.item(4, 0)
        item.setText(_translate("MainWindow", "成交量总手总和"))
        item = self.eachTimeInfoTable.item(5, 0)
        item.setText(_translate("MainWindow", "成交额总和"))
        item = self.eachTimeInfoTable.item(6, 0)
        item.setText(_translate("MainWindow", "当日落地涨跌幅"))
        item = self.eachTimeInfoTable.item(7, 0)
        item.setText(_translate("MainWindow", "当日落地净值"))
        self.eachTimeInfoTable.setSortingEnabled(__sortingEnabled)
        __sortingEnabled = self.historyTable.isSortingEnabled()
        self.historyTable.setSortingEnabled(False)
        item = self.historyTable.item(0, 0)
        item.setText(_translate("MainWindow", "交易日时间点计算结果记录区域"))
        item = self.historyTable.item(0, 1)
        item.setText(_translate("MainWindow", "基金实时估涨幅"))
        item = self.historyTable.item(0, 2)
        item.setText(_translate("MainWindow", "实时加权估涨幅"))
        item = self.historyTable.item(0, 3)
        item.setText(_translate("MainWindow", "主力净流入总和"))
        item = self.historyTable.item(0, 4)
        item.setText(_translate("MainWindow", "成交量总手总和"))
        item = self.historyTable.item(0, 5)
        item.setText(_translate("MainWindow", "成交额总和"))

        item = self.historyTable.item(1, 0)
        item.setText(_translate("MainWindow", "14:00"))
        item = self.historyTable.item(2, 0)
        item.setText(_translate("MainWindow", "14:15"))
        item = self.historyTable.item(3, 0)
        item.setText(_translate("MainWindow", "14:30"))
        item = self.historyTable.item(4, 0)
        item.setText(_translate("MainWindow", "14:40"))
        item = self.historyTable.item(5, 0)
        item.setText(_translate("MainWindow", "14:50"))
        item = self.historyTable.item(6, 0)
        item.setText(_translate("MainWindow", "14:57"))
        self.historyTable.setSortingEnabled(__sortingEnabled)

        # self.tabWidget.setTabText(self.tabWidget.indexOf(self.tab_1), _translate("MainWindow", "1"))
        # self.tabWidget.setTabText(self.tabWidget.indexOf(self.tab_2), _translate("MainWindow", "2"))
        # self.tabWidget.setTabText(self.tabWidget.indexOf(self.tab_3), _translate("MainWindow", "3"))
        # self.tabWidget.setTabText(self.tabWidget.indexOf(self.tab_4), _translate("MainWindow", "4"))
        # self.tabWidget.setTabText(self.tabWidget.indexOf(self.tab_5), _translate("MainWindow", "5"))
        # self.tabWidget.setTabText(self.tabWidget.indexOf(self.tab_6), _translate("MainWindow", "6"))
        # self.refreshAllTabBtn.setText(_translate("MainWindow", "刷新全部"))
        # self.createMutlTabBtn.setText(_translate("MainWindow", "生成多页表格"))

    def addEvent(self):
        _translate = QtCore.QCoreApplication.translate
        # current_dt = datetime.datetime.now().strftime('%Y年%m月%d日')
        item = self.shareCertificateDetailTable.item(0, 0)
        item.setText(_translate("MainWindow", ''))
        self.shareCertificateCode.returnPressed.connect(self.on_return_pressed)
        self.signelRefreshBtn.clicked.connect(self.clickRefresh)
        self.signelExportBtn.clicked.connect(self.exportSingle)

    def clickRefresh(self):
        refreshTh = Thread(target=self.refresh, kwargs={'istask': False})
        refreshTh.start()

    def initFundCode(self, code):
        self.shareCertificateCode.setText(code)
        self.on_return_pressed(isEnter=False)

    def on_return_pressed(self, isEnter=True):
        code = self.shareCertificateCode.text().strip()
        self.getShareCertificateName(code)
        self.tabWidget.setTabText(self.tabWidget.indexOf(self.tab_1), code)
        if code is not None and code != '':
            self.shareCertificateCode.setReadOnly(True)
            if isEnter:
                codes = config.get_val('fund.codes').split(',')
                try:
                    codes.remove('')
                except:
                    pass
                codes.append(code)
                config.set_val('fund.codes',
                               str(codes).replace('[', '').replace(']', '').replace('\'', '').replace(' ', ''))
                config.save_cfg()
        # self.refreshShareCertificateTable(code)
        # self.refreshShareCertificateDetailTable()

    def getShareCertificateName(self, code):
        _translate = QtCore.QCoreApplication.translate
        info = HttpBiz.searchfundName(code)
        item = self.fundTable.item(1, 1)
        item.setText(_translate("MainWindow", info.get('名称')))
        # date = info.get('日期')
        # # current_dt = datetime.datetime.now().strftime('%Y年%m月%d日')
        # current_dt = '' if date is None else time.strftime('%Y年%m月%d日', time.strptime(date, '%Y-%m-%d'))
        # item = self.shareCertificateDetailTable.item(0, 0)
        # item.setText(_translate("MainWindow", current_dt))

    def refreshShareCertificateTable(self, code):
        res = HttpBiz.getshareCertificateList(code)
        totalStockRate = res.get('totalStockRate')
        if totalStockRate is None:
            return
        dataList = res['stock']
        _translate = QtCore.QCoreApplication.translate
        item = self.shareCertificateTable.item(0, 1)
        item.setText(_translate("MainWindow", f'重仓占比({totalStockRate}%)'))
        idx = 1
        self.shareCertificateCodeList = []
        for data in dataList:
            item = self.shareCertificateTable.item(idx, 0)
            item.setText(_translate("MainWindow", data['thscodeHq']))
            item = self.shareCertificateTable.item(idx, 1)
            item.setText(_translate("MainWindow", str(data['fundNavRate']) + '%'))
            item = self.shareCertificateTable.item(idx, 2)
            item.setText(_translate("MainWindow", data['secName']))
            self.shareCertificateCodeList.append(data['thscodeHq'])
            idx += 1

    def refreshShareCertificateDetailTable(self):
        brush1 = QtGui.QBrush(QtGui.QColor(226, 239, 218))  # 绿色
        brush1.setStyle(QtCore.Qt.SolidPattern)
        brush2 = QtGui.QBrush(QtGui.QColor(248, 203, 173))  # 红色
        brush2.setStyle(QtCore.Qt.SolidPattern)
        _translate = QtCore.QCoreApplication.translate
        idx = 2
        for code in self.shareCertificateCodeList:
            info = HttpBiz.getCurrentInfo(code)

            zhangfu = info.get('涨幅')
            item = self.shareCertificateDetailTable.item(idx, 0)
            item.setText(_translate("MainWindow", zhangfu))
            if zhangfu is None or zhangfu == '':
                pass
            elif zhangfu.find('-') > -1:
                item.setBackground(brush1)
            else:
                item.setBackground(brush2)
            zj = info.get('资金主力净流入')
            item = self.shareCertificateDetailTable.item(idx, 1)
            item.setText(_translate("MainWindow", zj))
            if zj is None or zj == '':
                pass
            elif zj.find('-') > -1:
                item.setBackground(brush1)
            else:
                item.setBackground(brush2)

            item = self.shareCertificateDetailTable.item(idx, 2)
            item.setText(_translate("MainWindow", info.get('振幅')))
            item = self.shareCertificateDetailTable.item(idx, 3)
            item.setText(_translate("MainWindow", info.get('总手')))
            item = self.shareCertificateDetailTable.item(idx, 4)
            item.setText(_translate("MainWindow", info.get('成交额')))
            item = self.shareCertificateDetailTable.item(idx, 5)
            item.setText(_translate("MainWindow", info.get('量比')))
            item = self.shareCertificateDetailTable.item(idx, 6)
            item.setText(_translate("MainWindow", info.get('委比')))
            item = self.shareCertificateDetailTable.item(idx, 7)
            item.setText(_translate("MainWindow", info.get('换手率')))
            item = self.shareCertificateDetailTable.item(idx, 8)
            item.setText(_translate("MainWindow", info.get('内盘')))
            item = self.shareCertificateDetailTable.item(idx, 9)
            item.setText(_translate("MainWindow", info.get('外盘')))
            idx += 1

    def refreshEachTimeInfoTable(self, code):
        _translate = QtCore.QCoreApplication.translate
        brush1 = QtGui.QBrush(QtGui.QColor(226, 239, 218))  # 绿色
        brush1.setStyle(QtCore.Qt.SolidPattern)
        brush2 = QtGui.QBrush(QtGui.QColor(248, 203, 173))  # 红色
        brush2.setStyle(QtCore.Qt.SolidPattern)
        brush5 = QtGui.QBrush(QtGui.QColor(217, 217, 217))  # 浅灰
        brush5.setStyle(QtCore.Qt.SolidPattern)
        brush4 = QtGui.QBrush(QtGui.QColor(255, 242, 204))  # 米黄
        brush4.setStyle(QtCore.Qt.SolidPattern)
        guzhi = HttpBiz.getguzhi(code)
        item = self.eachTimeInfoTable.item(0, 1)
        gjz = '' if guzhi.get('估算净值') is None else guzhi.get('估算净值')
        item.setText(_translate("MainWindow", gjz))

        zhangfu = '' if guzhi.get('估算涨幅') is None else guzhi.get('估算涨幅')
        item = self.eachTimeInfoTable.item(1, 1)
        item.setText(_translate("MainWindow", zhangfu))
        if zhangfu is None or zhangfu == '':
            item.setBackground(brush4)
            pass
        elif zhangfu.find('-') > -1:
            item.setBackground(brush1)
        else:
            item.setBackground(brush2)

        jiaquanzhangfu = self.calcjiaquanzhangfu()
        item = self.eachTimeInfoTable.item(2, 1)
        item.setText(_translate("MainWindow", jiaquanzhangfu))
        if jiaquanzhangfu is None or jiaquanzhangfu == '':
            pass
        elif jiaquanzhangfu.find('-') > -1:
            item.setBackground(brush1)
        else:
            item.setBackground(brush2)

        zhuliliuru = self.calczhuliliuru()
        item = self.eachTimeInfoTable.item(3, 1)
        item.setText(_translate("MainWindow", zhuliliuru))
        if zhuliliuru is None:
            pass
        elif zhuliliuru.find('-') > -1:
            item.setBackground(brush1)
        else:
            item.setBackground(brush2)

        chengjiaoliang = self.calcchengjiaoliang()
        item = self.eachTimeInfoTable.item(4, 1)
        item.setText(_translate("MainWindow", chengjiaoliang))

        chengjiaoe = self.calcchengjiaoe()
        item = self.eachTimeInfoTable.item(5, 1)
        item.setText(_translate("MainWindow", chengjiaoe))

        t1 = datetime.datetime.strptime(str(datetime.datetime.now().date()) + '08:00', '%Y-%m-%d%H:%M')
        t2 = datetime.datetime.strptime(str(datetime.datetime.now().date()) + '15:00', '%Y-%m-%d%H:%M')
        info = HttpBiz.getLDJZ(code)

        zf = '' if info.get('涨幅') is None or info.get('涨幅') == '' else info.get('涨幅') + '%'
        item = self.eachTimeInfoTable.item(6, 1)
        item.setText(_translate("MainWindow", zf))
        nowt = datetime.datetime.now()
        if nowt < t2 and nowt > t1:
            item.setBackground(brush5)
        else:
            if zf is None or zf == '':
                pass
            elif zf.find('-') > -1:
                item.setBackground(brush1)
            else:
                item.setBackground(brush2)
        jz = '' if info.get('净值') is None else info.get('净值')
        item = self.eachTimeInfoTable.item(7, 1)
        item.setText(_translate("MainWindow", jz))

    # 实时加权估涨幅
    def calcjiaquanzhangfu(self):
        totalzb = self.convertToFloat(re.findall('\((.*?)\)', self.shareCertificateTable.item(0, 1).text())[0])
        if totalzb == 0:
            return ''
        zf1 = self.convertToFloat(self.shareCertificateDetailTable.item(2, 0).text())
        zf2 = self.convertToFloat(self.shareCertificateDetailTable.item(3, 0).text())
        zf3 = self.convertToFloat(self.shareCertificateDetailTable.item(4, 0).text())
        zf4 = self.convertToFloat(self.shareCertificateDetailTable.item(5, 0).text())
        zf5 = self.convertToFloat(self.shareCertificateDetailTable.item(6, 0).text())
        zf6 = self.convertToFloat(self.shareCertificateDetailTable.item(7, 0).text())
        zf7 = self.convertToFloat(self.shareCertificateDetailTable.item(8, 0).text())
        zf8 = self.convertToFloat(self.shareCertificateDetailTable.item(9, 0).text())
        zf9 = self.convertToFloat(self.shareCertificateDetailTable.item(10, 0).text())
        zf10 = self.convertToFloat(self.shareCertificateDetailTable.item(11, 0).text())
        zb1 = self.convertToFloat(self.shareCertificateTable.item(1, 1).text())
        zb2 = self.convertToFloat(self.shareCertificateTable.item(2, 1).text())
        zb3 = self.convertToFloat(self.shareCertificateTable.item(3, 1).text())
        zb4 = self.convertToFloat(self.shareCertificateTable.item(4, 1).text())
        zb5 = self.convertToFloat(self.shareCertificateTable.item(5, 1).text())
        zb6 = self.convertToFloat(self.shareCertificateTable.item(6, 1).text())
        zb7 = self.convertToFloat(self.shareCertificateTable.item(7, 1).text())
        zb8 = self.convertToFloat(self.shareCertificateTable.item(8, 1).text())
        zb9 = self.convertToFloat(self.shareCertificateTable.item(9, 1).text())
        zb10 = self.convertToFloat(self.shareCertificateTable.item(10, 1).text())
        res = (
                      zf1 * zb1 + zf2 * zb2 + zf3 * zb3 + zf4 * zb4 + zf5 * zb5 + zf6 * zb6 + zf7 * zb7 + zf8 * zb8 + zf9 * zb9 + zf10 * zb10) / totalzb
        jiaquanzhangfu = str(round(res * 100, 2)) + '%'
        return jiaquanzhangfu

    def convertToFloat(self, text, isPercent=True):
        if text == '':
            return 0
        if isPercent:
            text = text.replace('%', '')
            num = float(text) / 100
            return num
        else:
            return float(text)

    # 资金主力流入总和
    def calczhuliliuru(self):
        zf1 = self.convertToFloat(self.shareCertificateDetailTable.item(2, 1).text(), False)
        zf2 = self.convertToFloat(self.shareCertificateDetailTable.item(3, 1).text(), False)
        zf3 = self.convertToFloat(self.shareCertificateDetailTable.item(4, 1).text(), False)
        zf4 = self.convertToFloat(self.shareCertificateDetailTable.item(5, 1).text(), False)
        zf5 = self.convertToFloat(self.shareCertificateDetailTable.item(6, 1).text(), False)
        zf6 = self.convertToFloat(self.shareCertificateDetailTable.item(7, 1).text(), False)
        zf7 = self.convertToFloat(self.shareCertificateDetailTable.item(8, 1).text(), False)
        zf8 = self.convertToFloat(self.shareCertificateDetailTable.item(9, 1).text(), False)
        zf9 = self.convertToFloat(self.shareCertificateDetailTable.item(10, 1).text(), False)
        zf10 = self.convertToFloat(self.shareCertificateDetailTable.item(11, 1).text(), False)
        return str(round(zf1 + zf2 + zf3 + zf4 + zf5 + zf6 + zf7 + zf8 + zf9 + zf10, 2))

    # 成交量总和
    def calcchengjiaoliang(self):
        zf1 = self.convertToFloat(self.shareCertificateDetailTable.item(2, 3).text(), False)
        zf2 = self.convertToFloat(self.shareCertificateDetailTable.item(3, 3).text(), False)
        zf3 = self.convertToFloat(self.shareCertificateDetailTable.item(4, 3).text(), False)
        zf4 = self.convertToFloat(self.shareCertificateDetailTable.item(5, 3).text(), False)
        zf5 = self.convertToFloat(self.shareCertificateDetailTable.item(6, 3).text(), False)
        zf6 = self.convertToFloat(self.shareCertificateDetailTable.item(7, 3).text(), False)
        zf7 = self.convertToFloat(self.shareCertificateDetailTable.item(8, 3).text(), False)
        zf8 = self.convertToFloat(self.shareCertificateDetailTable.item(9, 3).text(), False)
        zf9 = self.convertToFloat(self.shareCertificateDetailTable.item(10, 3).text(), False)
        zf10 = self.convertToFloat(self.shareCertificateDetailTable.item(11, 3).text(), False)
        return str(round(zf1 + zf2 + zf3 + zf4 + zf5 + zf6 + zf7 + zf8 + zf9 + zf10, 2))

    # 成交额总和
    def calcchengjiaoe(self):
        zf1 = self.convertToFloat(self.shareCertificateDetailTable.item(2, 4).text(), False)
        zf2 = self.convertToFloat(self.shareCertificateDetailTable.item(3, 4).text(), False)
        zf3 = self.convertToFloat(self.shareCertificateDetailTable.item(4, 4).text(), False)
        zf4 = self.convertToFloat(self.shareCertificateDetailTable.item(5, 4).text(), False)
        zf5 = self.convertToFloat(self.shareCertificateDetailTable.item(6, 4).text(), False)
        zf6 = self.convertToFloat(self.shareCertificateDetailTable.item(7, 4).text(), False)
        zf7 = self.convertToFloat(self.shareCertificateDetailTable.item(8, 4).text(), False)
        zf8 = self.convertToFloat(self.shareCertificateDetailTable.item(9, 4).text(), False)
        zf9 = self.convertToFloat(self.shareCertificateDetailTable.item(10, 4).text(), False)
        zf10 = self.convertToFloat(self.shareCertificateDetailTable.item(11, 4).text(), False)
        return str(round(zf1 + zf2 + zf3 + zf4 + zf5 + zf6 + zf7 + zf8 + zf9 + zf10, 2))

    def refresh(self, istask=True):
        code = self.shareCertificateCode.text().strip()
        if code is None or code == '':
            return
        currentDt = self.initJobColor()
        if istask and HttpBiz.isBreak():
            return
        _translate = QtCore.QCoreApplication.translate
        current_dt = datetime.datetime.now().strftime('%Y年%m月%d日')
        item = self.shareCertificateDetailTable.item(0, 0)
        item.setText(_translate("MainWindow", current_dt))
        try:
            self.refreshShareCertificateTable(code)
        except Exception as e:
            print(e)
            traceback.print_exc()
        try:
            self.refreshShareCertificateDetailTable()
        except Exception as e:
            print(e)
            traceback.print_exc()
        try:
            self.refreshEachTimeInfoTable(code)
        except Exception as e:
            print(e)
            traceback.print_exc()
        # currentDt = '14:00'
        try:
            self.refreshHistoryDatas(currentDt)
        except Exception as e:
            print(e)
            traceback.print_exc()

    def initJobColor(self):
        brush2 = QtGui.QBrush(QtGui.QColor(128, 128, 128))  # 深灰
        brush2.setStyle(QtCore.Qt.SolidPattern)
        brush3 = QtGui.QBrush(QtGui.QColor(255, 192, 0))  # 橘黄
        brush3.setStyle(QtCore.Qt.SolidPattern)
        brush4 = QtGui.QBrush(QtGui.QColor(255, 242, 204))  # 米黄
        brush4.setStyle(QtCore.Qt.SolidPattern)
        nowt = datetime.datetime.now()
        # nowt = datetime.datetime.strptime(str(datetime.datetime.now().date()) + '14:01', '%Y-%m-%d%H:%M')
        currentDt = ''
        t1 = datetime.datetime.strptime(str(nowt.date()) + '8:00', '%Y-%m-%d%H:%M')
        t2 = datetime.datetime.strptime(str(nowt.date()) + '15:00', '%Y-%m-%d%H:%M')

        tt1 = datetime.datetime.strptime(str(nowt.date()) + '14:00', '%Y-%m-%d%H:%M')
        tt2 = datetime.datetime.strptime(str(nowt.date()) + '14:15', '%Y-%m-%d%H:%M')
        tt3 = datetime.datetime.strptime(str(nowt.date()) + '14:30', '%Y-%m-%d%H:%M')
        tt4 = datetime.datetime.strptime(str(nowt.date()) + '14:40', '%Y-%m-%d%H:%M')
        tt5 = datetime.datetime.strptime(str(nowt.date()) + '14:50', '%Y-%m-%d%H:%M')
        tt6 = datetime.datetime.strptime(str(nowt.date()) + '14:57', '%Y-%m-%d%H:%M')

        if nowt >= t1 and nowt < t2:
            if nowt >= tt1 and nowt < tt2:
                currentDt = '14:00'
                item = self.jobTimeTable.item(0, 0)
                item.setBackground(brush3)
                for i in range(1, 7):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush4)
            elif nowt >= tt2 and nowt < tt3:
                currentDt = '14:15'
                item = self.jobTimeTable.item(0, 0)
                item.setBackground(brush2)
                item = self.jobTimeTable.item(1, 0)
                item.setBackground(brush3)
                for i in range(2, 7):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush4)
            elif nowt >= tt3 and nowt < tt4:
                currentDt = '14:30'
                for i in range(0, 2):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush2)
                item = self.jobTimeTable.item(2, 0)
                item.setBackground(brush3)
                for i in range(3, 7):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush4)
            elif nowt >= tt4 and nowt < tt5:
                currentDt = '14:40'
                for i in range(0, 3):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush2)
                item = self.jobTimeTable.item(3, 0)
                item.setBackground(brush3)
                for i in range(4, 7):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush4)
            elif nowt >= tt5 and nowt < tt6:
                currentDt = '14:50'
                for i in range(0, 4):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush2)
                item = self.jobTimeTable.item(4, 0)
                item.setBackground(brush3)
                for i in range(5, 7):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush4)
            elif nowt >= tt6 and nowt < t2:
                currentDt = '14:57'
                for i in range(0, 5):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush2)
                item = self.jobTimeTable.item(5, 0)
                item.setBackground(brush3)
                for i in range(6, 7):
                    item = self.jobTimeTable.item(i, 0)
                    item.setBackground(brush4)
        else:
            currentDt = '15:00-8:00'
            item = self.jobTimeTable.item(6, 0)
            item.setBackground(brush3)
            for i in range(6):
                item = self.jobTimeTable.item(i, 0)
                item.setBackground(brush2)
            self.checkRefreshStatus()
        return currentDt

    def initHistoryDatas(self):
        if not os.path.exists('cache'):
            os.makedirs('cache')
        code = self.shareCertificateCode.text().strip()
        if not os.path.exists(f'cache/计算结果历史记录_{code}.csv'):
            return
        _translate = QtCore.QCoreApplication.translate
        df = pd.read_csv(f'cache/计算结果历史记录_{code}.csv', encoding='utf-8-sig')
        df = df.fillna(value='')
        i = 1
        nowt = str(datetime.datetime.now().date())
        for row in df.values:
            t1 = row[0].split(' ')[0]
            if nowt != t1:
                return
            item = self.historyTable.item(i, 1)
            item.setText(_translate("MainWindow", row[1]))
            item = self.historyTable.item(i, 2)
            item.setText(_translate("MainWindow", row[2]))
            item = self.historyTable.item(i, 3)
            item.setText(_translate("MainWindow", str(row[3])))
            item = self.historyTable.item(i, 4)
            item.setText(_translate("MainWindow", str(row[4])))
            item = self.historyTable.item(i, 5)
            item.setText(_translate("MainWindow", str(row[5])))
            i += 1

    def refreshHistoryDatas(self, currentDt):
        _translate = QtCore.QCoreApplication.translate
        if currentDt == '' or currentDt == '15:00-8:00':
            return
        gzf = self.eachTimeInfoTable.item(1, 1).text().strip()
        jqgzf = self.eachTimeInfoTable.item(2, 1).text().strip()
        zlzh = self.eachTimeInfoTable.item(3, 1).text().strip()
        cjlzh = self.eachTimeInfoTable.item(4, 1).text().strip()
        cjezh = self.eachTimeInfoTable.item(5, 1).text().strip()
        for i in range(1, 7):
            if currentDt == self.historyTable.item(i, 0).text().strip():
                item = self.historyTable.item(i, 1)
                item.setText(_translate("MainWindow", gzf))
                item = self.historyTable.item(i, 2)
                item.setText(_translate("MainWindow", jqgzf))
                item = self.historyTable.item(i, 3)
                item.setText(_translate("MainWindow", zlzh))
                item = self.historyTable.item(i, 4)
                item.setText(_translate("MainWindow", cjlzh))
                item = self.historyTable.item(i, 5)
                item.setText(_translate("MainWindow", cjezh))
        dataList = []
        for i in range(1, 7):
            text0 = self.historyTable.item(i, 0).text().strip()
            text1 = self.historyTable.item(i, 1).text().strip()
            text2 = self.historyTable.item(i, 2).text().strip()
            text3 = self.historyTable.item(i, 3).text().strip()
            text4 = self.historyTable.item(i, 4).text().strip()
            text5 = self.historyTable.item(i, 5).text().strip()
            info = {
                '交易日时间点计算结果记录区域': str(datetime.datetime.now().date()) + ' ' + text0,
                '基金实时估涨幅': text1,
                '实时加权估涨幅': text2,
                '主力净流入总和': text3,
                '成交量总手总和': text4,
                '成交额总和': text5,
            }
            dataList.append(info)
        df = pd.DataFrame(dataList)
        code = self.shareCertificateCode.text().strip()
        df.to_csv(f'cache/计算结果历史记录_{code}.csv', mode='w', encoding='utf-8-sig', index=False, header=True)

    def checkRefreshStatus(self):
        t1 = datetime.datetime.strptime(str(datetime.datetime.now().date()) + '8:00', '%Y-%m-%d%H:%M')
        t2 = datetime.datetime.strptime(str(datetime.datetime.now().date()) + '15:00', '%Y-%m-%d%H:%M')
        nowt = datetime.datetime.now()
        if nowt > t1 and nowt < t2:
            self.signelRefreshBtn.setDisabled(True)
            self.signelRefreshBtn.setStyleSheet('''
                background-color: lightgray;
                border-radius:5px;
            ''')
        else:
            self.signelRefreshBtn.setDisabled(False)
            self.signelRefreshBtn.setStyleSheet('''
                background-color: rgb(142, 169, 219);
                border-radius:5px;
            ''')

    def exportSingle(self):
        self.export()
        msgBox = QMessageBox()
        msgBox.setWindowTitle("导出")
        msgBox.setText("导出成功，请到eport文件夹下查看结果")
        msgBox.addButton("确认", QMessageBox.AcceptRole)
        msgBox.setDefaultButton(QMessageBox.Cancel)
        msgBox.setStyleSheet("QMessageBox { background-color: rgb(255,255,255);}")
        msgBox.exec_()

    def export(self):
        workbook_copy, worksheet = ex.getXlsObj()
        code = self.shareCertificateCode.text().strip()
        name = self.fundTable.item(1, 1).text().strip()
        filename = f'页面导出_{code}_{name}'
        if os.path.exists(f'export/{filename}.xls'):
            try:
                os.remove(f'export/{filename}.xls')
            except:
                pass
        self.fillSheet(worksheet)
        try:
            ex.saveXls(workbook_copy, filename)
        except:
            pass

    def fillSheet(self, worksheet):
        ex.set_out_cell(worksheet, 1, 1, '')
        code = self.shareCertificateCode.text().strip()
        name = self.fundTable.item(1, 1).text().strip()
        ex.set_out_cell(worksheet, 1, 2, code)
        ex.set_out_cell(worksheet, 2, 2, name)
        # 重仓股表格
        ex.set_out_cell(worksheet, 4, 2, self.shareCertificateTable.item(0, 1).text().strip())
        for i in range(1, 11):
            for j in range(3):
                ex.set_out_cell(worksheet, i + 5, j + 1, self.shareCertificateTable.item(i, j).text().strip())
        # 各股票详情
        ex.set_out_cell(worksheet, 4, 4, self.shareCertificateDetailTable.item(0, 0).text().strip())
        for i in range(2, 12):
            for j in range(10):
                ex.set_out_cell(worksheet, i + 4, j + 4, self.shareCertificateDetailTable.item(i, j).text().strip())
        # 定时计算表格
        for i in range(8):
            ex.set_out_cell(worksheet, i + 16, 4, self.eachTimeInfoTable.item(i, 1).text().strip())
        # 历史记录表格
        for i in range(1, 7):
            for j in range(1, 6):
                ex.set_out_cell(worksheet, i + 24, (j * 2) + 2, self.historyTable.item(i, j).text().strip())

    def openpyxlfillSheet(self, worksheet):
        ex.openpyxlSetVal(worksheet, 1, 1, '')
        code = self.shareCertificateCode.text().strip()
        name = self.fundTable.item(1, 1).text().strip()
        ex.openpyxlSetVal(worksheet, 1 + 1, 2 + 1, code)
        ex.openpyxlSetVal(worksheet, 2 + 1, 2 + 1, name)
        # 重仓股表格
        ex.openpyxlSetVal(worksheet, 4 + 1, 2 + 1, self.shareCertificateTable.item(0, 1).text().strip())
        for i in range(1, 11):
            for j in range(3):
                ex.openpyxlSetVal(worksheet, i + 5 + 1, j + 1 + 1, self.shareCertificateTable.item(i, j).text().strip())
        # 各股票详情
        ex.openpyxlSetVal(worksheet, 4 + 1, 4 + 1, self.shareCertificateDetailTable.item(0, 0).text().strip())
        for i in range(2, 12):
            for j in range(10):
                ex.openpyxlSetVal(worksheet, i + 4 + 1, j + 4 + 1,
                                  self.shareCertificateDetailTable.item(i, j).text().strip())
        # 定时计算表格
        for i in range(8):
            ex.openpyxlSetVal(worksheet, i + 16 + 1, 4 + 1, self.eachTimeInfoTable.item(i, 1).text().strip())
        # 历史记录表格
        for i in range(1, 7):
            for j in range(1, 6):
                ex.openpyxlSetVal(worksheet, i + 24 + 1, (j * 2) + 2 + 1, self.historyTable.item(i, j).text().strip())
