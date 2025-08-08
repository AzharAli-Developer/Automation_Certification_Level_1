import os
from RPA.PDF import PDF
from locators import LocatorsPage
from RPA.Browser.Selenium import Selenium

class Task:
    """First level of Web Automation Certificates.

    Class open and login the website. Download the Excel file and fill the website registration form,
    take screenshot and create pdf of Sales Data.
    """
    def __init__(self):
        self.pdf = PDF()
        browser = Selenium()
        self.browser = LocatorsPage(browser)

    def open_website(self):
        """open website"""
        self.browser.open.website()

    def log_in_website(self):
        """login website"""

        self.browser.login.wait_until_visible()
        self.browser.login.input_text("maria")
        self.browser.password.input_text("thoushallnotpass")
        self.browser.button.click()

    def fill_and_submit_sales_form(self,data):
        """fill register form"""

        self.browser.first_name.wait_until_visible()
        self.browser.first_name.input_text(text=data['First Name'])
        self.browser.last_name.input_text(text=data['Last Name'])
        self.browser.sales_target.select_from_list(f'{data["Sales Target"]}')
        self.browser.sales.input_text(text=data['Sales'])
        self.browser.button.click()

    def download_excel_file(self):
        """download excel file"""
        self.browser.download.download_excel_file()

    def read_excel_and_fill_form(self):
        """read excel file and fill register form"""
        self.browser.workbook.open_workbook()
        excel_data = self.browser.workbook.read_worksheet()
        self.browser.workbook.close_workbook()
        for row in excel_data:
            self.fill_and_submit_sales_form(row)

    def take_sales_summary_screenshot(self):
        """take sales summary screenshot"""
        self.browser.capture.screenshoot()

    def create_pdf_sales_result(self):
        """create pdf of sales result"""
        self.browser.sales_result.wait_until_visible()
        html_data = self.browser.get.element_attributes()
        pdf_path = os.path.join(os.getcwd(), 'output/Sales_Result.pdf')
        self.pdf.html_to_pdf(html_data, pdf_path)

    def log_out_website(self):
        """logout website"""
        self.browser.log_out.wait_until_visible()
        self.browser.log_out.click_button()


task = Task()
task.open_website()
task.log_in_website()
task.download_excel_file()
task.read_excel_and_fill_form()
task.take_sales_summary_screenshot()
task.create_pdf_sales_result()
task.log_out_website()