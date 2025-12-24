import random
import time

class POSPaymentFlow:
    def __init__(self, customer_name, items):
        self.customer_name = customer_name
        self.items = items
        self.amount = sum(price for _, price in items)
        self.transaction_id = None

    def item_selection(self):
        print(f"[Item Selection] {self.customer_name} selected items:")
        for item, price in self.items:
            print(f"   - {item}: ₹{price}")
        print(f"Total Amount: ₹{self.amount}")
        return self.amount

    def initiate_payment(self, method="QR"):
        print(f"[Payment Initiation] Proceeding to payment via {method} method...")
        self.transaction_id = f"TXN{random.randint(10000, 99999)}"
        time.sleep(1)
        print(f"Generated Transaction ID: {self.transaction_id}")
        return self.transaction_id

    def customer_authorization(self):
        print("[Customer Authorization] Waiting for customer approval...")
        time.sleep(1)
        approved = random.choice([True, True, False])  # 2/3 chance of success
        if approved:
            print("✅ Customer approved payment request.")
            return True
        else:
            print("❌ Customer declined or timed out.")
            return False

    def payment_processing(self):
        print("[Payment Processing] Checking with payment gateway...")
        time.sleep(1)
        # Simulate random gateway response
        status = random.choice(["SUCCESS", "FAILURE"])
        print(f"Payment Gateway Response: {status}")
        return status

    def success_path(self):
        print("[Success Path] Saving invoice...")
        print(f"Invoice saved with Transaction ID: {self.transaction_id}")
        print("Sending confirmation notification...")
        print("Sending receipt to customer...")
        print("Reporting completed.")
        print("✅ End Success")

    def failure_path(self):
        print("[Failure Path] Invoice not saved.")
        print("Notifying user of failure...")
        registered = random.choice([True, False])
        if registered:
            print("Sending SMS notification...")
            print("Sending Email notification...")
        else:
            print("Guest user - notification limited.")
        print("❌ End Failure")

    def run(self):
        self.item_selection()
        self.initiate_payment()
        if self.customer_authorization():
            status = self.payment_processing()
            if status == "SUCCESS":
                self.success_path()
            else:
                self.failure_path()
        else:
            self.failure_path()


# -----------------------------
# Example Run
# -----------------------------
items = [("Milk", 50), ("Bread", 30), ("Eggs", 70)]
flow = POSPaymentFlow(customer_name="Rajesh", items=items)
flow.run()
