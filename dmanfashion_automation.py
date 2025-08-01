#!/usr/bin/env python3
"""
Selenium Automation Script for D-man Fashion Website with Allure Reporting
Website: https://dmanfashion.com/
Author: Generated Automation Script
"""

import time
import logging
import pandas as pd
import random
import string
import json
import os
import threading
import webbrowser
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from jinja2 import Template
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import TimeoutException, NoSuchElementException, ElementClickInterceptedException

class DManFashionAutomation:
    def __init__(self, headless=False, timeout=10, excel_file="customers.xlsx", thread_id=None):
        self.base_url = "https://dmanfashion.com"
        self.timeout = timeout
        self.excel_file = excel_file
        self.customers_data = []
        self.current_customer_index = 0
        self.test_results = []
        self.current_test = {}
        self.start_time = datetime.now()
        self.thread_id = thread_id or threading.current_thread().name
        self.thread_lock = threading.Lock()
        self.setup_logging()
        self.setup_driver(headless)
        self.load_customer_data()
        self.setup_allure_reporting()
        
    def setup_logging(self):
        log_filename = f'dmanfashion_automation_{self.thread_id}.log'
        self.logger = logging.getLogger(f"{__name__}_{self.thread_id}")
        self.logger.setLevel(logging.INFO)
        
        # Avoid duplicate handlers
        if not self.logger.handlers:
            formatter = logging.Formatter('%(asctime)s - [%(threadName)s] - %(levelname)s - %(message)s')
            
            # File handler for thread-specific logs
            file_handler = logging.FileHandler(log_filename)
            file_handler.setFormatter(formatter)
            self.logger.addHandler(file_handler)
            
            # Console handler
            console_handler = logging.StreamHandler()
            console_handler.setFormatter(formatter)
            self.logger.addHandler(console_handler)

    def setup_allure_reporting(self):
        """Setup Allure-style reporting directories and structures"""
        self.results_dir = f"allure-results-{self.thread_id}"
        self.screenshots_dir = os.path.join(self.results_dir, "screenshots")
        os.makedirs(self.results_dir, exist_ok=True)
        os.makedirs(self.screenshots_dir, exist_ok=True)
        
    def allure_step(self, step_name):
        """Decorator-like function to log steps"""
        def decorator(func):
            def wrapper(*args, **kwargs):
                self.logger.info(f"🔸 STEP: {step_name}")
                step_start = datetime.now()
                try:
                    result = func(*args, **kwargs)
                    step_end = datetime.now()
                    step_duration = (step_end - step_start).total_seconds()
                    
                    step_info = {
                        "name": step_name,
                        "start_time": step_start.isoformat(),
                        "end_time": step_end.isoformat(),
                        "duration": step_duration,
                        "status": "PASSED" if result else "FAILED"
                    }
                    
                    if "steps" not in self.current_test:
                        self.current_test["steps"] = []
                    self.current_test["steps"].append(step_info)
                    
                    # Take screenshot for key steps
                    if hasattr(self, 'driver'):
                        screenshot_name = f"step_{len(self.current_test['steps'])}_{step_name.replace(' ', '_').lower()}.png"
                        screenshot_path = os.path.join(self.screenshots_dir, screenshot_name)
                        try:
                            self.driver.save_screenshot(screenshot_path)
                            step_info["screenshot"] = screenshot_path
                        except:
                            pass
                    
                    return result
                except Exception as e:
                    step_end = datetime.now()
                    step_duration = (step_end - step_start).total_seconds()
                    
                    step_info = {
                        "name": step_name,
                        "start_time": step_start.isoformat(),
                        "end_time": step_end.isoformat(),
                        "duration": step_duration,
                        "status": "FAILED",
                        "error": str(e)
                    }
                    
                    if "steps" not in self.current_test:
                        self.current_test["steps"] = []
                    self.current_test["steps"].append(step_info)
                    
                    # Take error screenshot
                    if hasattr(self, 'driver'):
                        screenshot_name = f"error_{len(self.current_test['steps'])}_{step_name.replace(' ', '_').lower()}.png"
                        screenshot_path = os.path.join(self.screenshots_dir, screenshot_name)
                        try:
                            self.driver.save_screenshot(screenshot_path)
                            step_info["screenshot"] = screenshot_path
                        except:
                            pass
                    
                    raise e
            return wrapper
        return decorator
    
    def start_test(self, test_name, description=""):
        """Start a new test case"""
        self.current_test = {
            "name": test_name,
            "description": description,
            "start_time": datetime.now().isoformat(),
            "steps": []
        }
        self.logger.info(f"🧪 STARTING TEST: {test_name}")
    
    def end_test(self, status="PASSED"):
        """End current test case"""
        if self.current_test:
            self.current_test["end_time"] = datetime.now().isoformat()
            self.current_test["status"] = status
            self.test_results.append(self.current_test.copy())
            self.logger.info(f"✅ TEST COMPLETED: {self.current_test['name']} - {status}")
    
    def generate_allure_report(self):
        """Generate Allure-style JSON report"""
        report_data = {
            "test_suite": "D-man Fashion Automation",
            "start_time": self.start_time.isoformat(),
            "end_time": datetime.now().isoformat(),
            "total_tests": len(self.test_results),
            "passed_tests": len([t for t in self.test_results if t.get("status") == "PASSED"]),
            "failed_tests": len([t for t in self.test_results if t.get("status") == "FAILED"]),
            "tests": self.test_results
        }
        
        report_file = os.path.join(self.results_dir, "test_results.json")
        with open(report_file, 'w') as f:
            json.dump(report_data, f, indent=2)
        
        self.logger.info(f"📊 Allure-style report generated: {report_file}")
        return report_file

    def setup_driver(self, headless):
        chrome_options = Options()
        
        # Create unique user data directory for each thread
        user_data_dir = f"chrome_profile_{self.thread_id}"
        chrome_options.add_argument(f"--user-data-dir={user_data_dir}")
        
        # Configure for multiple browser instances
        if not headless:
            # Position windows for better visibility (staggered layout)
            thread_num = int(self.thread_id.split('-')[-1]) if '-' in self.thread_id else 1
            x_pos = (thread_num % 3) * 400  # 3 columns
            y_pos = ((thread_num - 1) // 3) * 300  # Multiple rows
            chrome_options.add_argument(f"--window-position={x_pos},{y_pos}")
        else:
            chrome_options.add_argument("--headless")
            
        # Essential options for multiple instances
        chrome_options.add_argument("--no-sandbox")
        chrome_options.add_argument("--disable-dev-shm-usage")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--window-size=1200,800")
        chrome_options.add_argument("--disable-extensions")
        chrome_options.add_argument("--disable-plugins")
        chrome_options.add_argument("--disable-images")  # Faster loading
        chrome_options.add_argument(f"--remote-debugging-port={9222 + (thread_num % 20)}")  # Unique debugging port
        chrome_options.add_argument("--disable-background-timer-throttling")
        chrome_options.add_argument("--disable-renderer-backgrounding")
        chrome_options.add_argument("--disable-backgrounding-occluded-windows")
        
        # Performance optimizations for multiple browsers
        chrome_options.add_experimental_option("useAutomationExtension", False)
        chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
        chrome_options.add_argument("--disable-blink-features=AutomationControlled")
        
        try:
            self.driver = webdriver.Chrome(options=chrome_options)
            self.wait = WebDriverWait(self.driver, self.timeout)
            self.logger.info(f"Chrome driver initialized successfully for {self.thread_id}")
            
            # Set window title for easy identification
            if not headless:
                self.driver.execute_script(f"document.title = 'DMan Fashion - {self.thread_id}';")
                
        except Exception as e:
            self.logger.error(f"Failed to initialize Chrome driver for {self.thread_id}: {e}")
            raise

    def load_customer_data(self):
        try:
            df = pd.read_excel(self.excel_file)
            self.customers_data = df.to_dict('records')
            self.total_customers = len(self.customers_data)
            self.logger.info(f"Loaded {self.total_customers} customer records from {self.excel_file}")
        except Exception as e:
            self.logger.warning(f"Could not load customer data: {e}")
            self.customers_data = []
            self.total_customers = 0
    
    def get_customer_count(self):
        """Get the total number of customers available in the Excel file"""
        return self.total_customers
    
    def get_recommended_runs(self, multiplier=1):
        """Get recommended number of test runs based on customer data"""
        if self.total_customers > 0:
            return self.total_customers * multiplier
        else:
            return 20  # Default fallback if no customer data

    def generate_random_email(self):
        domains = ['gmail.com', 'yahoo.com', 'hotmail.com', 'outlook.com']
        username = ''.join(random.choices(string.ascii_lowercase + string.digits, k=8))
        return f"{username}@{random.choice(domains)}"

    def generate_random_phone(self):
        return f"+880 {random.randint(1700, 1999)}-{random.randint(100000, 999999)}"

    def get_random_city_address(self):
        cities_addresses = {
            'Dhaka': [
                'Dhanmondi, Dhaka',
                'Gulshan, Dhaka', 
                'Banani, Dhaka',
                'Uttara, Dhaka',
                'Mirpur, Dhaka'
            ],
            'Chittagong': [
                'Agrabad, Chittagong',
                'Nasirabad, Chittagong',
                'Halishahar, Chittagong',
                'Panchlaish, Chittagong',
                'GEC, Chittagong'
            ]
        }
        
        city = random.choice(['Dhaka', 'Chittagong'])
        address = random.choice(cities_addresses[city])
        return city, address

    def get_customer_info(self):
        with self.thread_lock:
            if self.customers_data and self.current_customer_index < len(self.customers_data):
                customer = self.customers_data[self.current_customer_index]
                self.current_customer_index += 1
                
                # Process customer data
                opportunity = customer.get('Opportunity', '')
                contact_name = customer.get('Contact Name', '')
                phone = customer.get('Phone', '')
                
                # Use opportunity as name if contact name is missing
                name = contact_name if contact_name else opportunity
                
                # Generate random email
                email = self.generate_random_email()
                
                # Use provided phone or generate random
                phone_number = phone if phone else self.generate_random_phone()
                
                # Get random city and address
                city, address = self.get_random_city_address()
                
                return {
                    'name': name,
                    'email': email,
                    'phone': phone_number,
                    'city': city,
                    'address': address
                }
            else:
                # Generate completely random data if no Excel data
                city, address = self.get_random_city_address()
                return {
                    'name': f"Customer {random.randint(1000, 9999)}",
                    'email': self.generate_random_email(),
                    'phone': self.generate_random_phone(),
                    'city': city,
                    'address': address
                }

    def navigate_to_homepage(self):
        step_func = self.allure_step("Navigate to homepage")(self._navigate_to_homepage)
        return step_func()
    
    def _navigate_to_homepage(self):
        try:
            self.logger.info("Navigating to homepage")
            self.driver.get(self.base_url)
            self.wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            self.logger.info("Homepage loaded successfully")
            return True
        except TimeoutException:
            self.logger.error("Homepage failed to load within timeout")
            return False

    def test_navigation_menu(self):
        try:
            self.logger.info("Testing navigation menu")
            
            # Check for desktop menu
            try:
                menu_element = self.wait.until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, ".main-header-menu, .ast-builder-menu"))
                )
                self.logger.info("Desktop navigation menu found")
                
                # Get all menu items
                menu_items = self.driver.find_elements(By.CSS_SELECTOR, ".main-header-menu a, .ast-builder-menu a")
                self.logger.info(f"Found {len(menu_items)} menu items")
                
                return True
            except TimeoutException:
                # Check for mobile menu
                try:
                    mobile_menu = self.driver.find_element(By.CSS_SELECTOR, ".ast-builder-menu-mobile")
                    self.logger.info("Mobile navigation menu found")
                    return True
                except NoSuchElementException:
                    self.logger.warning("No navigation menu found")
                    return False
                    
        except Exception as e:
            self.logger.error(f"Error testing navigation menu: {e}")
            return False

    def test_search_functionality(self):
        try:
            self.logger.info("Testing search functionality")
            
            # Look for search input
            search_selectors = [
                ".wp-block-search__input",
                "input[type='search']",
                ".search-field",
                "#search"
            ]
            
            search_input = None
            for selector in search_selectors:
                try:
                    search_input = self.driver.find_element(By.CSS_SELECTOR, selector)
                    break
                except NoSuchElementException:
                    continue
            
            if search_input:
                self.logger.info("Search input found")
                search_input.clear()
                search_input.send_keys("fashion")
                time.sleep(1)
                
                # Try to find and click search button
                search_button_selectors = [
                    ".wp-block-search__button",
                    "button[type='submit']",
                    ".search-submit"
                ]
                
                for selector in search_button_selectors:
                    try:
                        search_button = self.driver.find_element(By.CSS_SELECTOR, selector)
                        search_button.click()
                        self.logger.info("Search executed successfully")
                        time.sleep(2)
                        return True
                    except NoSuchElementException:
                        continue
                        
                # If no button found, try pressing Enter
                search_input.send_keys("\n")
                self.logger.info("Search executed via Enter key")
                time.sleep(2)
                return True
            else:
                self.logger.warning("Search input not found")
                return False
                
        except Exception as e:
            self.logger.error(f"Error testing search functionality: {e}")
            return False

    def navigate_to_shop(self):
        try:
            self.logger.info("Navigating to shop page")
            self.driver.get(f"{self.base_url}/shop/")
            self.wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            self.logger.info("Shop page loaded successfully")
            return True
        except TimeoutException:
            self.logger.error("Shop page failed to load within timeout")
            return False

    def test_product_listing(self):
        try:
            self.logger.info("Testing product listing")
            
            # Look for WooCommerce product elements
            product_selectors = [
                ".woocommerce .products .product",
                ".product",
                ".wc-block-grid__product",
                "[class*='product']"
            ]
            
            products = []
            for selector in product_selectors:
                try:
                    products = self.driver.find_elements(By.CSS_SELECTOR, selector)
                    if products:
                        break
                except NoSuchElementException:
                    continue
            
            if products:
                self.logger.info(f"Found {len(products)} products")
                
                # Test first product interaction
                if len(products) > 0:
                    first_product = products[0]
                    self.driver.execute_script("arguments[0].scrollIntoView();", first_product)
                    time.sleep(1)
                    
                    # Try to find product title and price
                    try:
                        title = first_product.find_element(By.CSS_SELECTOR, ".woocommerce-loop-product__title, .product-title, h2, h3")
                        self.logger.info(f"Product title: {title.text}")
                    except NoSuchElementException:
                        self.logger.warning("Product title not found")
                    
                    try:
                        price = first_product.find_element(By.CSS_SELECTOR, ".price, .woocommerce-Price-amount")
                        self.logger.info(f"Product price: {price.text}")
                    except NoSuchElementException:
                        self.logger.warning("Product price not found")
                
                return True
            else:
                self.logger.warning("No products found on shop page")
                return False
                
        except Exception as e:
            self.logger.error(f"Error testing product listing: {e}")
            return False

    def test_add_to_cart(self):
        try:
            self.logger.info("Testing add to cart functionality")
            
            # Look for add to cart buttons
            cart_button_selectors = [
                ".add_to_cart_button",
                "[data-product_id]",
                ".single_add_to_cart_button",
                "button[name='add-to-cart']"
            ]
            
            cart_button = None
            for selector in cart_button_selectors:
                try:
                    cart_buttons = self.driver.find_elements(By.CSS_SELECTOR, selector)
                    if cart_buttons:
                        cart_button = cart_buttons[0]
                        break
                except NoSuchElementException:
                    continue
            
            if cart_button:
                self.driver.execute_script("arguments[0].scrollIntoView();", cart_button)
                time.sleep(1)
                
                try:
                    cart_button.click()
                    self.logger.info("Add to cart button clicked")
                    time.sleep(2)
                    return True
                except ElementClickInterceptedException:
                    # Try JavaScript click if regular click fails
                    self.driver.execute_script("arguments[0].click();", cart_button)
                    self.logger.info("Add to cart button clicked via JavaScript")
                    time.sleep(2)
                    return True
            else:
                self.logger.warning("Add to cart button not found")
                return False
                
        except Exception as e:
            self.logger.error(f"Error testing add to cart: {e}")
            return False

    def navigate_to_cart(self):
        try:
            self.logger.info("Navigating to cart page")
            self.driver.get(f"{self.base_url}/cart/")
            self.wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            self.logger.info("Cart page loaded successfully")
            return True
        except TimeoutException:
            self.logger.error("Cart page failed to load within timeout")
            return False

    def test_cart_functionality(self):
        try:
            self.logger.info("Testing cart functionality")
            
            # Check for cart items
            cart_selectors = [
                ".woocommerce-cart-form",
                ".cart_item",
                ".wc-block-cart",
                "[class*='cart']"
            ]
            
            cart_found = False
            for selector in cart_selectors:
                try:
                    cart_element = self.driver.find_element(By.CSS_SELECTOR, selector)
                    cart_found = True
                    self.logger.info(f"Cart element found: {selector}")
                    break
                except NoSuchElementException:
                    continue
            
            if not cart_found:
                self.logger.info("Empty cart or cart elements not found")
            
            # Look for checkout button
            checkout_selectors = [
                ".checkout-button",
                ".wc-proceed-to-checkout",
                "a[href*='checkout']",
                "[class*='checkout']"
            ]
            
            for selector in checkout_selectors:
                try:
                    checkout_button = self.driver.find_element(By.CSS_SELECTOR, selector)
                    self.logger.info("Checkout button found")
                    return True
                except NoSuchElementException:
                    continue
            
            self.logger.warning("Checkout button not found")
            return False
            
        except Exception as e:
            self.logger.error(f"Error testing cart functionality: {e}")
            return False

    def navigate_to_checkout(self):
        try:
            self.logger.info("Navigating to checkout page")
            self.driver.get(f"{self.base_url}/checkout/")
            self.wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            self.logger.info("Checkout page loaded successfully")
            return True
        except TimeoutException:
            self.logger.error("Checkout page failed to load within timeout")
            return False

    def test_checkout_form(self):
        try:
            self.logger.info("Testing checkout form")
            
            # Look for checkout form elements
            form_selectors = [
                ".woocommerce-checkout",
                ".checkout",
                "form[name='checkout']",
                "#order_review"
            ]
            
            form_found = False
            for selector in form_selectors:
                try:
                    form_element = self.driver.find_element(By.CSS_SELECTOR, selector)
                    form_found = True
                    self.logger.info(f"Checkout form found: {selector}")
                    break
                except NoSuchElementException:
                    continue
            
            if form_found:
                # Look for common form fields
                field_selectors = [
                    "#billing_first_name",
                    "#billing_email",
                    "[name*='billing']",
                    "input[type='email']"
                ]
                
                for selector in field_selectors:
                    try:
                        field = self.driver.find_element(By.CSS_SELECTOR, selector)
                        self.logger.info(f"Form field found: {selector}")
                    except NoSuchElementException:
                        continue
                
                return True
            else:
                self.logger.warning("Checkout form not found")
                return False
                
        except Exception as e:
            self.logger.error(f"Error testing checkout form: {e}")
            return False

    def click_random_product(self):
        try:
            self.logger.info("Clicking random product")
            
            # Scroll to products section
            products_section = self.driver.find_element(By.CSS_SELECTOR, ".products.columns-4")
            self.driver.execute_script("arguments[0].scrollIntoView({ behavior: 'smooth', block: 'start' });", products_section)
            time.sleep(1)
            
            # Get all products
            products = self.driver.find_elements(By.CSS_SELECTOR, ".products.columns-4 .product")
            if products:
                import random
                random_product = random.choice(products)
                product_link = random_product.find_element(By.CSS_SELECTOR, "a.woocommerce-LoopProduct-link")
                product_link.click()
                self.logger.info("Random product clicked successfully")
                time.sleep(3)
                return True
            else:
                self.logger.warning("No products found")
                return False
                
        except Exception as e:
            self.logger.error(f"Error clicking random product: {e}")
            return False

    def select_random_size(self):
        try:
            self.logger.info("Selecting random size")
            import random
            
            # Wait for size options to be clickable
            size_options = self.wait.until(EC.presence_of_all_elements_located((By.CSS_SELECTOR, ".cfvsw-swatches-option")))
            
            if size_options:
                random_size = random.choice(size_options)
                self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, ".cfvsw-swatches-option")))
                self.driver.execute_script("arguments[0].scrollIntoView();", random_size)
                self.wait.until(EC.element_to_be_clickable(random_size))
                random_size.click()
                self.logger.info("Random size selected")
                return True
            else:
                self.logger.warning("No size options found")
                return False
                
        except Exception as e:
            self.logger.error(f"Error selecting random size: {e}")
            return False

    def set_random_quantity(self):
        try:
            self.logger.info("Setting random quantity")
            import random
            
            # Wait for quantity input to be clickable
            quantity_input = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "input.qty")))
            
            # Generate random quantity between 1-9
            quantity = random.randint(1, 9)
            
            self.driver.execute_script("arguments[0].scrollIntoView();", quantity_input)
            quantity_input.clear()
            quantity_input.send_keys(str(quantity))
            self.logger.info(f"Quantity set to {quantity}")
            return True
                
        except Exception as e:
            self.logger.error(f"Error setting random quantity: {e}")
            return False

    def click_add_to_cart(self):
        try:
            self.logger.info("Clicking add to cart")
            
            # Wait for add to cart button to be clickable
            add_to_cart_btn = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, ".single_add_to_cart_button")))
            self.driver.execute_script("arguments[0].scrollIntoView();", add_to_cart_btn)
            add_to_cart_btn.click()
            self.logger.info("Add to cart clicked")
            return True
                
        except Exception as e:
            self.logger.error(f"Error clicking add to cart: {e}")
            return False

    def click_view_cart(self):
        try:
            self.logger.info("Clicking view cart")
            
            # Wait for view cart button to be clickable
            view_cart_btn = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "a.wc-forward")))
            self.driver.execute_script("arguments[0].scrollIntoView();", view_cart_btn)
            view_cart_btn.click()
            self.logger.info("View cart clicked")
            return True
                
        except Exception as e:
            self.logger.error(f"Error clicking view cart: {e}")
            return False

    def click_order_now(self):
        try:
            self.logger.info("Clicking Order Now button")
            
            # Wait for Order Now button to be clickable
            order_now_btn = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, ".checkout-button")))
            self.driver.execute_script("arguments[0].scrollIntoView();", order_now_btn)
            order_now_btn.click()
            self.logger.info("Order Now clicked")
            return True
                
        except Exception as e:
            self.logger.error(f"Error clicking Order Now: {e}")
            return False

    def fill_checkout_form(self):
        try:
            self.logger.info("Filling checkout form")
            
            # Get customer information
            customer_info = self.get_customer_info()
            self.logger.info(f"Using customer data: {customer_info}")
            
            # Fill email
            email_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_email")))
            email_field.clear()
            email_field.send_keys(customer_info['email'])
            
            # Fill name
            name_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_first_name")))
            name_field.clear()
            name_field.send_keys(customer_info['name'])
            
            # Fill phone
            phone_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_phone")))
            phone_field.clear()
            phone_field.send_keys(customer_info['phone'])
            
            # Fill city
            city_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_city")))
            city_field.clear()
            city_field.send_keys(customer_info['city'])
            
            # Fill address
            address_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_address_1")))
            address_field.clear()
            address_field.send_keys(customer_info['address'])
            
            self.logger.info("Checkout form filled successfully")
            return True
                
        except Exception as e:
            self.logger.error(f"Error filling checkout form: {e}")
            return False

    def click_place_order(self):
        try:
            self.logger.info("Clicking Place Order button")
            
            # Re-find the Place Order button to avoid stale element
            place_order_btn = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#place_order")))
            self.driver.execute_script("arguments[0].scrollIntoView();", place_order_btn)
            
            # Use JavaScript click to avoid interception issues
            self.driver.execute_script("arguments[0].click();", place_order_btn)
            self.logger.info("Place Order clicked")
            
            return True
                
        except Exception as e:
            self.logger.error(f"Error clicking Place Order: {e}")
            return False

    def verify_purchase_success(self, expected_customer_info=None):
        try:
            self.logger.info("Verifying purchase success and customer information")
            
            # Wait for Thank You page to load
            thank_you_element = self.wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, ".elementor-heading-title")))
            
            if "thank you" not in thank_you_element.text.lower():
                self.logger.warning("Thank you page not found")
                return False
            
            self.logger.info("✅ Thank you page confirmed!")
            
            # Verify customer information if provided
            if expected_customer_info:
                return self.verify_customer_details(expected_customer_info)
            
            return True
                
        except Exception as e:
            self.logger.error(f"Error verifying purchase: {e}")
            return False

    def verify_customer_details(self, expected_info):
        try:
            self.logger.info("Verifying customer details on thank you page")
            
            # Wait for customer details address block
            address_element = self.wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "address")))
            address_text = address_element.text
            
            # Get phone and email from specific elements
            try:
                phone_element = self.driver.find_element(By.CSS_SELECTOR, ".woocommerce-customer-details--phone")
                displayed_phone = phone_element.text.strip()
            except:
                displayed_phone = ""
            
            try:
                email_element = self.driver.find_element(By.CSS_SELECTOR, ".woocommerce-customer-details--email")
                displayed_email = email_element.text.strip()
            except:
                displayed_email = ""
            
            # Extract name and address from address text
            address_lines = address_text.split('\n')
            displayed_name = address_lines[0].strip() if address_lines else ""
            displayed_address = address_lines[1].strip() if len(address_lines) > 1 else ""
            displayed_city = address_lines[2].strip() if len(address_lines) > 2 else ""
            
            # Log what we found
            self.logger.info(f"Expected: Name='{expected_info['name']}', Email='{expected_info['email']}', Phone='{expected_info['phone']}', City='{expected_info['city']}'")
            self.logger.info(f"Displayed: Name='{displayed_name}', Email='{displayed_email}', Phone='{displayed_phone}', City='{displayed_city}'")
            
            # Verify each field
            verification_results = {
                'name_match': expected_info['name'].lower() in displayed_name.lower(),
                'email_match': expected_info['email'].lower() == displayed_email.lower(),
                'phone_match': expected_info['phone'] == displayed_phone,
                'city_match': expected_info['city'].lower() in displayed_city.lower()
            }
            
            all_match = all(verification_results.values())
            
            if all_match:
                self.logger.info("✅ CUSTOMER DETAILS VERIFIED - All information matches!")
            else:
                self.logger.warning(f"❌ CUSTOMER DETAILS MISMATCH: {verification_results}")
            
            return all_match
                
        except Exception as e:
            self.logger.error(f"Error verifying customer details: {e}")
            return False

    def run_single_automation(self):
        try:
            self.start_test("Complete Purchase Flow", "End-to-end automation from product selection to order completion")
            
            # Store customer info for verification  
            customer_info = None
            
            results = {}
            
            # Execute steps with reporting
            step_func = self.allure_step("Navigate to homepage")(lambda: self._navigate_to_homepage())
            results["homepage_navigation"] = step_func()
            
            step_func = self.allure_step("Click random product")(lambda: self.click_random_product())
            results["random_product_click"] = step_func()
            
            step_func = self.allure_step("Select random size")(lambda: self.select_random_size())
            results["random_size_selection"] = step_func()
            
            step_func = self.allure_step("Set random quantity")(lambda: self.set_random_quantity())
            results["random_quantity_set"] = step_func()
            
            step_func = self.allure_step("Click add to cart")(lambda: self.click_add_to_cart())
            results["add_to_cart_click"] = step_func()
            
            step_func = self.allure_step("Click view cart")(lambda: self.click_view_cart())
            results["view_cart_click"] = step_func()
            
            step_func = self.allure_step("Click order now")(lambda: self.click_order_now())
            results["order_now_click"] = step_func()
            
            # Store customer info before form filling
            customer_info = self.get_customer_info()
            self.current_test["customer_info"] = customer_info
            
            step_func = self.allure_step("Fill checkout form")(lambda: self.fill_checkout_form_with_info(customer_info))
            results["checkout_form_fill"] = step_func()
            
            step_func = self.allure_step("Click place order")(lambda: self.click_place_order())
            results["place_order_click"] = step_func()
            
            step_func = self.allure_step("Verify purchase success")(lambda: self.verify_purchase_success(customer_info))
            results["purchase_verification"] = step_func()
            
            # Check if all steps passed
            all_passed = all(results.values())
            self.logger.info(f"Single run results: {results}")
            self.logger.info(f"All steps passed: {all_passed}")
            
            self.current_test["results"] = results
            self.end_test("PASSED" if all_passed else "FAILED")
            
            return results, all_passed
            
        except Exception as e:
            self.logger.error(f"Error during single automation: {e}")
            self.end_test("FAILED")
            return None, False

    def fill_checkout_form_with_info(self, customer_info):
        try:
            self.logger.info("Filling checkout form")
            self.logger.info(f"Using customer data: {customer_info}")
            
            # Fill email
            email_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_email")))
            email_field.clear()
            email_field.send_keys(customer_info['email'])
            
            # Fill name
            name_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_first_name")))
            name_field.clear()
            name_field.send_keys(customer_info['name'])
            
            # Fill phone
            phone_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_phone")))
            phone_field.clear()
            phone_field.send_keys(customer_info['phone'])
            
            # Fill city
            city_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_city")))
            city_field.clear()
            city_field.send_keys(customer_info['city'])
            
            # Fill address
            address_field = self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#billing_address_1")))
            address_field.clear()
            address_field.send_keys(customer_info['address'])
            
            # Wait for Place Order button to be clickable (indicates form is ready)
            self.logger.info("Waiting for Place Order button to be ready...")
            self.wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#place_order")))
            
            self.logger.info("Checkout form filled successfully")
            return True
                
        except Exception as e:
            self.logger.error(f"Error filling checkout form: {e}")
            return False

    def run_parallel_automation(self, total_runs=20, max_workers=5, force_headless=None):
        """
        Run automation tests in parallel using ThreadPoolExecutor
        Args:
            total_runs: Total number of automation runs
            max_workers: Maximum number of parallel threads
        """
        try:
            self.logger.info(f"Starting parallel automation - {total_runs} runs with {max_workers} workers")
            
            all_results = []
            successful_runs = 0
            failed_runs = []
            
            # Create a function to run a single automation instance
            def run_single_instance(run_number):
                thread_id = f"Thread-{run_number}"
                # Use force_headless if provided, otherwise use opposite of what we want (multiple windows)
                use_headless = force_headless if force_headless is not None else False
                automation = DManFashionAutomation(
                    headless=use_headless,  # Show multiple browser windows by default for parallel execution
                    timeout=self.timeout,
                    excel_file=self.excel_file,
                    thread_id=thread_id
                )
                
                try:
                    self.logger.info(f"🚀 Starting run {run_number}")
                    results, success = automation.run_single_automation()
                    
                    # Generate individual report
                    report_file = automation.generate_allure_report()
                    
                    return {
                        'run_number': run_number,
                        'thread_id': thread_id,
                        'results': results,
                        'success': success,
                        'report_file': report_file
                    }
                except Exception as e:
                    self.logger.error(f"❌ Run {run_number} failed: {e}")
                    return {
                        'run_number': run_number,
                        'thread_id': thread_id,
                        'results': None,
                        'success': False,
                        'error': str(e)
                    }
                finally:
                    automation.close()
            
            # Execute runs in parallel
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                # Submit all jobs
                future_to_run = {
                    executor.submit(run_single_instance, run_num): run_num 
                    for run_num in range(1, total_runs + 1)
                }
                
                # Collect results as they complete
                for future in as_completed(future_to_run):
                    run_result = future.result()
                    all_results.append(run_result)
                    
                    if run_result['success']:
                        successful_runs += 1
                        self.logger.info(f"✅ Run {run_result['run_number']} - SUCCESS")
                    else:
                        failed_runs.append(run_result['run_number'])
                        self.logger.error(f"❌ Run {run_result['run_number']} - FAILED")
                    
                    # Progress update
                    completed = len(all_results)
                    self.logger.info(f"📊 Progress: {completed}/{total_runs} completed, {successful_runs} successful")
            
            # Retry failed tests
            retry_results = []
            if failed_runs:
                self.logger.info(f"\n🔄 RETRYING {len(failed_runs)} FAILED TESTS...")
                self.logger.info(f"{'='*60}")
                
                with ThreadPoolExecutor(max_workers=min(max_workers, len(failed_runs))) as retry_executor:
                    # Submit retry jobs
                    retry_future_to_run = {
                        retry_executor.submit(run_single_instance, f"RETRY-{run_num}"): run_num 
                        for run_num in failed_runs
                    }
                    
                    # Collect retry results
                    for future in as_completed(retry_future_to_run):
                        retry_result = future.result()
                        retry_results.append(retry_result)
                        
                        if retry_result['success']:
                            successful_runs += 1
                            self.logger.info(f"✅ RETRY {retry_result['run_number']} - SUCCESS")
                        else:
                            self.logger.error(f"❌ RETRY {retry_result['run_number']} - STILL FAILED")
                
                all_results.extend(retry_results)
            
            # Generate consolidated report
            consolidated_report = self.generate_consolidated_report(all_results)
            
            # Generate HTML report
            html_report = self.generate_html_report(all_results, total_runs, successful_runs, len(failed_runs), max_workers)
            
            # Final summary
            self.logger.info(f"\n{'='*60}")
            self.logger.info("PARALLEL EXECUTION SUMMARY")
            self.logger.info(f"{'='*60}")
            self.logger.info(f"Total Runs: {total_runs}")
            self.logger.info(f"Successful: {successful_runs}")
            self.logger.info(f"Failed: {total_runs - successful_runs}")
            self.logger.info(f"Success Rate: {(successful_runs/total_runs)*100:.1f}%")
            self.logger.info(f"Max Workers: {max_workers}")
            if retry_results:
                self.logger.info(f"Retried Tests: {len(retry_results)}")
            
            return {
                "total_runs": total_runs,
                "successful_runs": successful_runs,
                "failed_runs": total_runs - successful_runs,
                "success_rate": (successful_runs/total_runs)*100,
                "max_workers": max_workers,
                "all_results": all_results,
                "retry_results": retry_results,
                "html_report": html_report,
                "consolidated_report": consolidated_report
            }
            
        except Exception as e:
            self.logger.error(f"Error during parallel automation: {e}")
            return None
    
    def generate_consolidated_report(self, all_results):
        """Generate a consolidated report from all parallel runs"""
        try:
            consolidated_data = {
                "execution_type": "parallel",
                "start_time": self.start_time.isoformat(),
                "end_time": datetime.now().isoformat(),
                "total_runs": len(all_results),
                "successful_runs": len([r for r in all_results if r['success']]),
                "failed_runs": len([r for r in all_results if not r['success']]),
                "parallel_results": all_results
            }
            
            # Save consolidated report
            consolidated_report = "consolidated_parallel_report.json"
            with open(consolidated_report, 'w') as f:
                json.dump(consolidated_data, f, indent=2)
            
            self.logger.info(f"📊 Consolidated parallel report generated: {consolidated_report}")
            return consolidated_report
            
        except Exception as e:
            self.logger.error(f"Error generating consolidated report: {e}")
            return None
    
    def generate_html_report(self, all_results, total_runs, successful_runs, failed_runs, max_workers):
        """Generate HTML Allure-style report"""
        try:
            # Calculate statistics
            success_rate = (successful_runs / total_runs) * 100
            end_time = datetime.now()
            duration = (end_time - self.start_time).total_seconds()
            
            # Prepare data for template
            template_data = {
                'title': 'D-man Fashion Automation Report',
                'start_time': self.start_time.strftime('%Y-%m-%d %H:%M:%S'),
                'end_time': end_time.strftime('%Y-%m-%d %H:%M:%S'),
                'duration': f"{duration:.2f}",
                'total_runs': total_runs,
                'successful_runs': successful_runs,
                'failed_runs': failed_runs,
                'success_rate': f"{success_rate:.2f}",
                'max_workers': max_workers,
                'results': all_results
            }
            
            # HTML template
            html_template = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ title }}</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #f5f7fa; }
        .container { max-width: 1200px; margin: 0 auto; padding: 20px; }
        .header { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; text-align: center; padding: 40px 20px; border-radius: 10px; margin-bottom: 30px; box-shadow: 0 4px 6px rgba(0,0,0,0.1); }
        .header h1 { font-size: 2.5em; margin-bottom: 10px; }
        .header p { font-size: 1.2em; opacity: 0.9; }
        .stats { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 20px; margin-bottom: 30px; }
        .stat-card { background: white; padding: 25px; border-radius: 10px; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }
        .stat-card h3 { font-size: 2em; margin-bottom: 10px; }
        .stat-card p { color: #666; font-size: 1.1em; }
        .success { color: #28a745; }
        .danger { color: #dc3545; }
        .info { color: #17a2b8; }
        .warning { color: #ffc107; }
        .results-section { background: white; border-radius: 10px; padding: 30px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }
        .results-table { width: 100%; border-collapse: collapse; margin-top: 20px; }
        .results-table th, .results-table td { padding: 12px; text-align: left; border-bottom: 1px solid #ddd; }
        .results-table th { background: #f8f9fa; font-weight: 600; }
        .status-badge { padding: 4px 12px; border-radius: 20px; font-size: 0.9em; font-weight: 500; }
        .status-success { background: #d4edda; color: #155724; }
        .status-failed { background: #f8d7da; color: #721c24; }
        .progress-bar { width: 100%; height: 20px; background: #e9ecef; border-radius: 10px; overflow: hidden; margin: 10px 0; }
        .progress-fill { height: 100%; background: linear-gradient(90deg, #28a745, #20c997); transition: width 0.3s ease; }
        .screenshot-link { color: #007bff; text-decoration: none; }
        .screenshot-link:hover { text-decoration: underline; }
        .retry-badge { background: #fff3cd; color: #856404; padding: 2px 8px; border-radius: 12px; font-size: 0.8em; margin-left: 8px; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🚀 {{ title }}</h1>
            <p>Automated E-commerce Testing Results</p>
        </div>
        
        <div class="stats">
            <div class="stat-card">
                <h3 class="info">{{ total_runs }}</h3>
                <p>Total Tests</p>
            </div>
            <div class="stat-card">
                <h3 class="success">{{ successful_runs }}</h3>
                <p>Passed</p>
            </div>
            <div class="stat-card">
                <h3 class="danger">{{ failed_runs }}</h3>
                <p>Failed</p>
            </div>
            <div class="stat-card">
                <h3 class="warning">{{ success_rate }}%</h3>
                <p>Success Rate</p>
            </div>
        </div>
        
        <div class="stats">
            <div class="stat-card">
                <h3 class="info">{{ duration }}s</h3>
                <p>Total Duration</p>
            </div>
            <div class="stat-card">
                <h3 class="info">{{ max_workers }}</h3>
                <p>Parallel Workers</p>
            </div>
            <div class="stat-card">
                <h3 class="info">{{ start_time }}</h3>
                <p>Start Time</p>
            </div>
            <div class="stat-card">
                <h3 class="info">{{ end_time }}</h3>
                <p>End Time</p>
            </div>
        </div>
        
        <div class="progress-bar">
            <div class="progress-fill" style="width: {{ success_rate }}%"></div>
        </div>
        
        <div class="results-section">
            <h2>📊 Test Results</h2>
            <table class="results-table">
                <thead>
                    <tr>
                        <th>Run #</th>
                        <th>Thread ID</th>
                        <th>Status</th>
                        <th>Customer Info</th>
                        <th>Report</th>
                    </tr>
                </thead>
                <tbody>
                    {% for result in results %}
                    <tr>
                        <td>
                            {{ result.run_number }}
                            {% if 'RETRY' in result.run_number|string %}
                            <span class="retry-badge">RETRY</span>
                            {% endif %}
                        </td>
                        <td>{{ result.thread_id }}</td>
                        <td>
                            {% if result.success %}
                            <span class="status-badge status-success">✅ PASSED</span>
                            {% else %}
                            <span class="status-badge status-failed">❌ FAILED</span>
                            {% endif %}
                        </td>
                        <td>
                            {% if result.results and result.results.customer_info %}
                            {{ result.results.customer_info.name }} ({{ result.results.customer_info.city }})
                            {% else %}
                            N/A
                            {% endif %}
                        </td>
                        <td>
                            {% if result.report_file %}
                            <a href="{{ result.report_file }}" class="screenshot-link">📄 View Report</a>
                            {% else %}
                            N/A
                            {% endif %}
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
        </div>
    </div>
</body>
</html>
            """
            
            # Generate HTML
            template = Template(html_template)
            html_content = template.render(**template_data)
            
            # Save HTML report
            html_report_path = "allure_report.html"
            with open(html_report_path, 'w', encoding='utf-8') as f:
                f.write(html_content)
            
            self.logger.info(f"🌐 HTML report generated: {html_report_path}")
            return html_report_path
            
        except Exception as e:
            self.logger.error(f"Error generating HTML report: {e}")
            return None
    
    def open_report_in_browser(self, html_report_path):
        """Open the HTML report in the default browser"""
        try:
            if html_report_path and os.path.exists(html_report_path):
                abs_path = os.path.abspath(html_report_path)
                webbrowser.open(f'file://{abs_path}')
                self.logger.info(f"🌐 Opening report in browser: {abs_path}")
                return True
            else:
                self.logger.error("HTML report file not found")
                return False
        except Exception as e:
            self.logger.error(f"Error opening report in browser: {e}")
            return False
    
    def generate_sequential_html_report(self, total_runs, successful_runs, failed_runs, retry_results):
        """Generate HTML report for sequential execution"""
        try:
            # Calculate statistics
            success_rate = (successful_runs / total_runs) * 100
            end_time = datetime.now()
            duration = (end_time - self.start_time).total_seconds()
            
            template_data = {
                'title': 'D-man Fashion Sequential Automation Report',
                'start_time': self.start_time.strftime('%Y-%m-%d %H:%M:%S'),
                'end_time': end_time.strftime('%Y-%m-%d %H:%M:%S'),
                'duration': f"{duration:.2f}",
                'total_runs': total_runs,
                'successful_runs': successful_runs,
                'failed_runs': failed_runs,
                'success_rate': f"{success_rate:.2f}",
                'max_workers': 1,  # Sequential = 1 worker
                'retry_results': retry_results
            }
            
            # Simplified HTML template for sequential
            html_template = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ title }}</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #f5f7fa; }
        .container { max-width: 1200px; margin: 0 auto; padding: 20px; }
        .header { background: linear-gradient(135deg, #28a745 0%, #20c997 100%); color: white; text-align: center; padding: 40px 20px; border-radius: 10px; margin-bottom: 30px; box-shadow: 0 4px 6px rgba(0,0,0,0.1); }
        .header h1 { font-size: 2.5em; margin-bottom: 10px; }
        .header p { font-size: 1.2em; opacity: 0.9; }
        .stats { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 20px; margin-bottom: 30px; }
        .stat-card { background: white; padding: 25px; border-radius: 10px; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }
        .stat-card h3 { font-size: 2em; margin-bottom: 10px; }
        .stat-card p { color: #666; font-size: 1.1em; }
        .success { color: #28a745; }
        .danger { color: #dc3545; }
        .info { color: #17a2b8; }
        .warning { color: #ffc107; }
        .progress-bar { width: 100%; height: 20px; background: #e9ecef; border-radius: 10px; overflow: hidden; margin: 10px 0; }
        .progress-fill { height: 100%; background: linear-gradient(90deg, #28a745, #20c997); transition: width 0.3s ease; }
        .execution-mode { background: #e7f3ff; border: 2px solid #007bff; border-radius: 10px; padding: 20px; margin: 20px 0; text-align: center; }
        .execution-mode h3 { color: #007bff; margin-bottom: 10px; }
        .retry-section { background: white; border-radius: 10px; padding: 30px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); margin-top: 20px; }
        .retry-badge { background: #fff3cd; color: #856404; padding: 5px 15px; border-radius: 20px; font-size: 0.9em; display: inline-block; margin: 5px; }
        .status-success { background: #d4edda; color: #155724; padding: 5px 15px; border-radius: 20px; }
        .status-failed { background: #f8d7da; color: #721c24; padding: 5px 15px; border-radius: 20px; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🔄 {{ title }}</h1>
            <p>Sequential E-commerce Testing Results</p>
        </div>
        
        <div class="execution-mode">
            <h3>📊 Sequential Execution Mode</h3>
            <p>Tests executed one after another for reliable results</p>
        </div>
        
        <div class="stats">
            <div class="stat-card">
                <h3 class="info">{{ total_runs }}</h3>
                <p>Total Tests</p>
            </div>
            <div class="stat-card">
                <h3 class="success">{{ successful_runs }}</h3>
                <p>Passed</p>
            </div>
            <div class="stat-card">
                <h3 class="danger">{{ failed_runs }}</h3>
                <p>Failed</p>
            </div>
            <div class="stat-card">
                <h3 class="warning">{{ success_rate }}%</h3>
                <p>Success Rate</p>
            </div>
        </div>
        
        <div class="stats">
            <div class="stat-card">
                <h3 class="info">{{ duration }}s</h3>
                <p>Total Duration</p>
            </div>
            <div class="stat-card">
                <h3 class="info">Sequential</h3>
                <p>Execution Mode</p>
            </div>
            <div class="stat-card">
                <h3 class="info">{{ start_time }}</h3>
                <p>Start Time</p>
            </div>
            <div class="stat-card">
                <h3 class="info">{{ end_time }}</h3>
                <p>End Time</p>
            </div>
        </div>
        
        <div class="progress-bar">
            <div class="progress-fill" style="width: {{ success_rate }}%"></div>
        </div>
        
        {% if retry_results %}
        <div class="retry-section">
            <h2>🔄 Retry Results</h2>
            <p>The following failed tests were automatically retried:</p>
            <div style="margin-top: 15px;">
                {% for retry in retry_results %}
                <div style="margin: 10px 0;">
                    <span class="retry-badge">{{ retry.run_number }}</span>
                    {% if retry.success %}
                    <span class="status-success">✅ RETRY SUCCESS</span>
                    {% else %}
                    <span class="status-failed">❌ RETRY FAILED</span>
                    {% endif %}
                </div>
                {% endfor %}
            </div>
        </div>
        {% endif %}
        
        <div class="retry-section">
            <h2>📈 Execution Summary</h2>
            <ul style="list-style: none; padding: 0;">
                <li style="margin: 10px 0; padding: 10px; background: #f8f9fa; border-radius: 5px;">
                    ✅ <strong>{{ successful_runs }}</strong> tests completed successfully
                </li>
                <li style="margin: 10px 0; padding: 10px; background: #f8f9fa; border-radius: 5px;">
                    ❌ <strong>{{ failed_runs }}</strong> tests failed initially
                </li>
                {% if retry_results %}
                <li style="margin: 10px 0; padding: 10px; background: #f8f9fa; border-radius: 5px;">
                    🔄 <strong>{{ retry_results|length }}</strong> tests were retried
                </li>
                {% endif %}
                <li style="margin: 10px 0; padding: 10px; background: #e7f3ff; border-radius: 5px;">
                    📊 Overall success rate: <strong>{{ success_rate }}%</strong>
                </li>
            </ul>
        </div>
    </div>
</body>
</html>
            """
            
            # Generate HTML
            template = Template(html_template)
            html_content = template.render(**template_data)
            
            # Save HTML report
            html_report_path = "sequential_allure_report.html"
            with open(html_report_path, 'w', encoding='utf-8') as f:
                f.write(html_content)
            
            self.logger.info(f"🌐 Sequential HTML report generated: {html_report_path}")
            return html_report_path
            
        except Exception as e:
            self.logger.error(f"Error generating sequential HTML report: {e}")
            return None

    def run_full_automation(self, total_runs=20):
        try:
            self.logger.info(f"Starting full automation - {total_runs} runs")
            
            successful_runs = 0
            failed_runs = []
            
            # Run automation multiple times
            for run_number in range(1, total_runs + 1):
                self.logger.info(f"\n=== RUN {run_number}/{total_runs} ===")
                
                results, success = self.run_single_automation()
                
                if success:
                    successful_runs += 1
                    self.logger.info(f"✅ RUN {run_number} - SUCCESS")
                else:
                    failed_runs.append(run_number)
                    self.logger.error(f"❌ RUN {run_number} - FAILED")
                
                # Reset customer index for next run
                if self.current_customer_index >= len(self.customers_data):
                    self.current_customer_index = 0
                
                self.logger.info(f"Progress: {successful_runs}/{run_number} successful")
            
            # Retry failed runs
            retry_results = []
            if failed_runs:
                self.logger.info(f"\n🔄 RETRYING {len(failed_runs)} FAILED RUNS...")
                self.logger.info(f"{'='*60}")
                
                retry_count = 0
                for failed_run in failed_runs:
                    retry_count += 1
                    self.logger.info(f"\n=== RETRY {retry_count}/{len(failed_runs)} (Original Run #{failed_run}) ===")
                    
                    results, success = self.run_single_automation()
                    retry_results.append({
                        'run_number': f"RETRY-{failed_run}",
                        'success': success,
                        'results': results
                    })
                    
                    if success:
                        successful_runs += 1
                        self.logger.info(f"✅ RETRY {retry_count} - SUCCESS")
                    else:
                        self.logger.error(f"❌ RETRY {retry_count} - FAILED AGAIN")
            
            # Generate HTML report for sequential execution
            html_report = self.generate_sequential_html_report(total_runs, successful_runs, len(failed_runs), retry_results)
            
            # Final summary
            self.logger.info(f"\n=== FINAL SUMMARY ===")
            self.logger.info(f"Total Successful: {successful_runs}")
            self.logger.info(f"Total Failed: {total_runs - successful_runs}")
            self.logger.info(f"Success Rate: {(successful_runs/total_runs)*100:.1f}%")
            if retry_results:
                self.logger.info(f"Retried Tests: {len(retry_results)}")
            
            return {
                "total_runs": total_runs,
                "successful_runs": successful_runs,
                "failed_runs": total_runs - successful_runs,
                "success_rate": (successful_runs/total_runs)*100,
                "retry_results": retry_results,
                "html_report": html_report
            }
            
        except Exception as e:
            self.logger.error(f"Error during full automation: {e}")
            return None

    def close(self):
        if hasattr(self, 'driver'):
            try:
                self.driver.quit()
                self.logger.info(f"Browser closed for {self.thread_id}")
            except Exception as e:
                self.logger.warning(f"Error closing browser for {self.thread_id}: {e}")
        
        # Clean up chrome profile directory
        try:
            import shutil
            profile_dir = f"chrome_profile_{self.thread_id}"
            if os.path.exists(profile_dir):
                shutil.rmtree(profile_dir, ignore_errors=True)
                self.logger.info(f"Cleaned up profile directory: {profile_dir}")
        except Exception as e:
            self.logger.warning(f"Error cleaning up profile directory: {e}")
        
        # Generate final report
        if self.test_results:
            report_file = self.generate_allure_report()
            return report_file
        return None
    
    @staticmethod
    def cleanup_all_profiles():
        """Clean up all chrome profile directories"""
        try:
            import shutil
            import glob
            profile_dirs = glob.glob("chrome_profile_*")
            for profile_dir in profile_dirs:
                if os.path.exists(profile_dir):
                    shutil.rmtree(profile_dir, ignore_errors=True)
                    print(f"🧹 Cleaned up: {profile_dir}")
            if profile_dirs:
                print(f"🧹 Cleaned up {len(profile_dirs)} Chrome profile directories")
        except Exception as e:
            print(f"Warning: Error during cleanup: {e}")

def main():
    import argparse
    parser = argparse.ArgumentParser(description='DMan Fashion Automation Script - Multiple Browser Windows')
    parser.add_argument('--runs', type=int, default=20, help='Number of automation runs to execute (default: 20)')
    parser.add_argument('--headless', action='store_true', help='Run browser in headless mode (default: visible windows)')
    parser.add_argument('--parallel', action='store_true', help='Run tests in parallel mode with multiple browser windows (default: sequential)')
    parser.add_argument('--workers', type=int, default=5, help='Number of parallel browser windows (default: 5, max: 10)')
    args = parser.parse_args()
    
    # Limit workers to reasonable range for multiple browser windows
    if args.workers > 10:
        print("⚠️  Warning: Limiting workers to 10 for system performance")
        args.workers = 10
    elif args.workers < 1:
        args.workers = 1
    
    automation = None
    try:
        automation = DManFashionAutomation(headless=args.headless)
        
        # Choose execution mode
        if args.parallel:
            if args.headless:
                print(f"🚀 Running {args.runs} tests in PARALLEL mode with {args.workers} workers (HEADLESS)")
            else:
                print(f"🚀 Running {args.runs} tests in PARALLEL mode with {args.workers} BROWSER WINDOWS")
                print(f"📱 You will see {args.workers} Chrome windows opening simultaneously!")
                print(f"🎯 Each window will handle tests independently")
                input("Press Enter to start multiple browser windows...")
                
            results = automation.run_parallel_automation(total_runs=args.runs, max_workers=args.workers, force_headless=args.headless)
            execution_type = "PARALLEL"
        else:
            print(f"🔄 Running {args.runs} tests in SEQUENTIAL mode")
            results = automation.run_full_automation(total_runs=args.runs)
            execution_type = "SEQUENTIAL"
        
        print("\n" + "="*60)
        print(f"FINAL {execution_type} AUTOMATION SUMMARY")
        print("="*60)
        
        if results:
            print(f"Total Runs: {results['total_runs']}")
            print(f"Successful: {results['successful_runs']}")
            print(f"Failed: {results['failed_runs']}")
            print(f"Success Rate: {results['success_rate']:.1f}%")
            
            if args.parallel:
                print(f"Workers Used: {results['max_workers']}")
                if 'retry_results' in results and results['retry_results']:
                    print(f"Retried Tests: {len(results['retry_results'])}")
                print(f"📁 Individual reports: allure-results-Thread-*/")
                print(f"📊 Consolidated report: {results['consolidated_report']}")
                
                # Open HTML report in browser
                if 'html_report' in results and results['html_report']:
                    print(f"🌐 HTML report: {results['html_report']}")
                    automation.open_report_in_browser(results['html_report'])
            
        else:
            print("Automation failed to complete")
            
    except Exception as e:
        print(f"Error running automation: {e}")
    finally:
        print(f"\n🧹 Cleaning up browser instances and profiles...")
        
        if automation and not args.parallel:
            report_file = automation.close()
            if report_file:
                print(f"\n📊 Detailed report generated: {report_file}")
                print(f"📁 Screenshots available in: allure-results/screenshots/")
                print(f"🔍 View report with: cat {report_file}")
            
            # Open HTML report for sequential execution
            if results and 'html_report' in results and results['html_report']:
                print(f"🌐 HTML report: {results['html_report']}")
                automation.open_report_in_browser(results['html_report'])
            
            if not report_file and not (results and results.get('html_report')):
                print("No report generated")
        elif automation:
            automation.close()
        
        # Clean up all Chrome profiles created during parallel execution
        if args.parallel:
            DManFashionAutomation.cleanup_all_profiles()
            print(f"✅ All {args.workers} browser instances have been closed and cleaned up")

if __name__ == "__main__":
    main()