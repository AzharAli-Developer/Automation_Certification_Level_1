import  os


class WebElement:
    def __init__(self, browser, locator = None):
        self.browser = browser
        self.locator = locator

    def website(self):
        self.browser.open_available_browser(self.locator)

    def click(self):
        self.browser.click_element(self.locator)

    def click_button(self):
        self.browser.click_button(self.locator)

    def input_text(self, text):
        self.browser.input_text(self.locator, text)

    def get_text(self):
        return self.browser.get_text(self.locator)

    def is_visible(self):
        return self.browser.is_element_visible(self.locator)

    def select_from_list(self, selector):
        self.browser.select_from_list_by_value(self.locator, selector)

    def wait_until_visible(self, timeout=10):
        self.browser.wait_until_element_is_visible(self.locator, timeout)

    def download_excel_file(self):
        excel_path = os.path.join(os.getcwd(), 'output/SalesData.xlsx')
        self.browser.download(url=self.locator, target_file=excel_path, overwrite=True)

    def open_workbook(self):
        excel_path = os.path.join(os.getcwd(), 'output/SalesData.xlsx')
        self.browser.open_workbook(excel_path)

    def read_worksheet(self):
        return self.browser.read_worksheet_as_table("data", header=True)

    def close_workbook(self):
        return self.browser.close_workbook()

    def screenshoot(self):
        file_path = os.path.join(os.getcwd(), 'output/sales_summary.png')
        self.browser.capture_element_screenshot(self.locator, filename=file_path)

    def element_attributes(self):
        return self.browser.get_element_attribute(self.locator, 'innerHTML')
