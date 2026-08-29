import os
from RPA.PDF import PDF
from RPA.HTTP import HTTP
from RPA.Excel.Files import Files
from RPA.Browser.Selenium import Selenium


class RobotSpareBinAutomation:
    """Automates the RobotSpareBin Industries sales reporting workflow.

    Handles site login, Excel data fetching, dynamic form filling,
    screenshot generation, and PDF export.
    """

    # Locators
    URL = "https://robotsparebinindustries.com/"
    EXCEL_URL = "https://robotsparebinindustries.com/SalesData.xlsx"

    USERNAME_INPUT = 'id:username'
    PASSWORD_INPUT = 'id:password'
    LOGIN_BUTTON = 'xpath://button[@type="submit"]'

    FIRST_NAME_INPUT = 'id:firstname'
    LAST_NAME_INPUT = 'id:lastname'
    SALES_TARGET_SELECT = 'id:salestarget'
    SALES_RESULT_INPUT = 'id:salesresult'
    SUBMIT_BUTTON = 'xpath://button[@type="submit"]'

    SALES_SUMMARY_ALERT = 'xpath://div[@role="alert"]'
    SALES_RESULTS_DIV = 'id:sales-results'
    LOGOUT_BUTTON = 'id:logout'

    def __init__(self):
        """Initializes the RPA library instances."""
        self.pdf = PDF()
        self.http = HTTP()
        self.excel = Files()
        self.browser = Selenium()

    def open_website(self):
        """Navigates to the RobotSpareBin Industries homepage."""
        self.browser.open_available_browser(self.URL)

    def log_in_website(self, username: str = "maria", password: str = "thoushallnotpass"):
        """Logs into the application using provided credentials.

        Args:
            username: The login username.
            password: The login password.
        """
        self.browser.wait_until_element_is_visible(self.USERNAME_INPUT)
        self.browser.input_text(self.USERNAME_INPUT, username)
        self.browser.input_text(self.PASSWORD_INPUT, password)
        self.browser.click_button(self.LOGIN_BUTTON)

    def download_excel_file(self):
        """Downloads the sales data spreadsheet to the output folder."""
        excel_path = os.path.join(os.getcwd(), 'output', 'SalesData.xlsx')
        self.http.download(url=self.EXCEL_URL, target_file=excel_path, overwrite=True)

    def fill_and_submit_sales_form(self, data: dict):
        """Fills out and submits a single row of sales data.

        Args:
            data: A dictionary containing sales form field values.
        """
        self.browser.wait_until_element_is_visible(self.FIRST_NAME_INPUT)
        self.browser.input_text(self.FIRST_NAME_INPUT, data['First Name'])
        self.browser.input_text(self.LAST_NAME_INPUT, data['Last Name'])
        self.browser.select_from_list_by_value(self.SALES_TARGET_SELECT, str(data['Sales Target']))
        self.browser.input_text(self.SALES_RESULT_INPUT, str(data['Sales']))
        self.browser.click_button(self.SUBMIT_BUTTON)

    def read_excel_and_fill_form(self):
        """Reads all rows from the downloaded Excel file and submits them sequentially."""
        excel_path = os.path.join(os.getcwd(), 'output', 'SalesData.xlsx')
        self.excel.open_workbook(excel_path)
        excel_data = self.excel.read_worksheet_as_table(header=True)
        self.excel.close_workbook()

        for row in excel_data:
            self.fill_and_submit_sales_form(row)

    def take_sales_summary_screenshot(self):
        """Captures a screenshot of the sales summary alert element."""
        self.browser.wait_until_element_is_visible(self.SALES_SUMMARY_ALERT)
        file_path = os.path.join(os.getcwd(), 'output', 'sales_summary.png')
        self.browser.capture_element_screenshot(self.SALES_SUMMARY_ALERT, filename=file_path)

    def create_pdf_sales_result(self):
        """Extracts the HTML contents of the results table and generates a PDF document."""
        self.browser.wait_until_element_is_visible(self.SALES_RESULTS_DIV)
        html_data = self.browser.get_element_attribute(self.SALES_RESULTS_DIV, 'innerHTML')
        pdf_path = os.path.join(os.getcwd(), 'output', 'Sales_Result.pdf')
        self.pdf.html_to_pdf(html_data, pdf_path)

    def log_out_website(self):
        """Logs out of the web portal and closes the browser session."""
        self.browser.wait_until_element_is_visible(self.LOGOUT_BUTTON)
        self.browser.click_button(self.LOGOUT_BUTTON)
        self.browser.close_browser()

    def run_all(self):
        """Executes the complete automation pipeline sequentially."""
        self.open_website()
        self.log_in_website()
        self.download_excel_file()
        self.read_excel_and_fill_form()
        self.take_sales_summary_screenshot()
        self.create_pdf_sales_result()
        self.log_out_website()


if __name__ == "__main__":
    bot = RobotSpareBinAutomation()
    bot.run_all()