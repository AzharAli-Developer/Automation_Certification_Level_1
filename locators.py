from RPA.HTTP import HTTP
from RPA.Excel.Files import Files
from web_element import WebElement

class LocatorsPage:
    """All locators are exist"""
    def __init__(self, browser):
        self.http = HTTP()
        self.file = Files()
        self.browser = browser

        #Open website
        self.open = WebElement(self.browser, "https://robotsparebinindustries.com/")

        #Login website
        self.login = WebElement(self.browser, '//input[@id="username"]')
        self.password = WebElement(self.browser, '//input[@id="password"]')
        self.button = WebElement(self.browser, '//button[@type="submit"]')

        #Fill and submit sales Form
        self.first_name = WebElement(self.browser, '//input[@id="firstname"]')
        self.last_name = WebElement(self.browser, '//input[@id="lastname"]')
        self.sales_target = WebElement(self.browser, '//select[@id="salestarget"]')
        self.sales = WebElement(self.browser, '//input[@id="salesresult"]')

        #Download excel file
        self.download = WebElement(self.http, 'https://robotsparebinindustries.com/SalesData.xlsx')

        #Read excel file
        self.workbook = WebElement(self.file)

        # take_sales_summary_screenshot
        self.capture = WebElement(self.browser, '//div[@role="alert"]')

        # create_pdf_sales_result
        self.sales_result = WebElement(self.browser, '//div[@id="sales-results"]')
        self.get = WebElement(self.browser, '//div[@id="sales-results"]')

        # log_out_website
        self.log_out = WebElement(self.browser, '//button[@id="logout"]')
        self.logout_button = WebElement(self.browser, '//button[@id="logout"]')