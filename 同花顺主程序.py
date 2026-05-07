import sys
from PyQt5.QtWidgets import QApplication, QMainWindow, QDesktopWidget
from PyQt5 import QtCore
import 同花顺界面
from PyQt5.QtGui import QGuiApplication

from PyQt5.QtCore import Qt

def center(mainWindow):
    # 获取屏幕坐标系
    screen = QDesktopWidget().screenGeometry()
    # 获取窗口坐标系
    size = mainWindow.geometry()
    newLeft = int((screen.width() - size.width()) / 2)
    newTop = int((screen.height() - size.height()) / 2)
    mainWindow.move(newLeft, newTop)


if __name__ == '__main__':
    # 适应高DPI设备
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling)
    # 解决图片在不同分辨率显示模糊问题
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps)
    # 解决软件不同缩放问题
    QApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)

    # QtCore.QCoreApplication.setAttribute(QtCore.Qt.AA_EnableHighDpiScaling)
    app = QApplication(sys.argv)
    mainWindow = QMainWindow()
    ui = 同花顺界面.Ui_MainWindow()
    ui.setupUi(mainWindow)
    center(mainWindow)
    mainWindow.show()
    sys.exit(app.exec_())
