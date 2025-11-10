# calculate how many products we have, per supplier
# lists products with inventory <10
# list each company with total inventory value (inventory * price)
# then write to spreadsheet:  calc and write each products'd inventory val
import openpyxl

inv_file = openpyxl.load_workbook("inventory.xlsx")
product_list = inv_file['Sheet1']

#products per supplier -- dictionary
products_per_supplier= {}
#total value of inventory per supplier --dictionary
inventory_value_per_supplier={}

#{supplier name}:xx
low_inventory={}

for product_row in range(2, product_list.max_row + 1): #starts from row 2, leaving out the title || range's second value is exclusive, so +1
    
    product_no=product_list.cell(product_row,1).value
    inventory=product_list.cell(product_row,2).value
    price = float(product_list.cell(product_row,3).value)
    supplier=product_list.cell(product_row,4).value
    inventory_price=product_list.cell(product_row,5) #column 5

    #products per supplier
    if supplier in products_per_supplier:
        curr_num_products = products_per_supplier.get(supplier) #assign the keys's value
        products_per_supplier[supplier]= curr_num_products + 1 #increment by one
    else:
        print(f"new supplier added -- {supplier}")
        products_per_supplier[supplier]=1 
    
    #list products with inventory <10
    inventory_conv=int(inventory)
    if inventory_conv < 10:
        low_inventory[product_no]=inventory_conv
    #value of inventory per supplier

    if supplier in inventory_value_per_supplier:
        inv_value=inventory_value_per_supplier.get(supplier)
        inventory_value_per_supplier[supplier]= inv_value + (inventory_conv * price)
    else:
        inventory_value_per_supplier[supplier]=inventory_conv*price

    #total price of each product -> adding tht into the file
    inventory_price.value=inventory_conv*price
inv_file.save("inventory_with_total_value.xlsx")

print()
for supplier in products_per_supplier:
    print (f"{supplier} has {products_per_supplier[supplier]} products here.")
print()
for item in inventory_value_per_supplier:
    print (f"supplier {item}'s total value is ${inventory_value_per_supplier[item]:.2f}")
print()
for product in low_inventory:
    print (f"item {product:.0f} has low inventory of: {low_inventory[product]}")

print(f"\ntatal value has been saved to \'inventory_with_total_value.xlsx\'")