import sys
sys.path.append('.')
from address_converter_v2 import AddressConverter

converter = AddressConverter()
address_data = converter.read_input_addresses()
print(f'Total addresses loaded: {len(address_data)}')
print('\nFirst 10 addresses:')
for i, (addr, is_complex) in enumerate(address_data[:10]):
    status = "Complex" if is_complex else "Non-Complex"
    print(f'{i+1}: {addr} - {status}')

print(f'\nLast 5 addresses:')
for i, (addr, is_complex) in enumerate(address_data[-5:], len(address_data)-4):
    status = "Complex" if is_complex else "Non-Complex"
    print(f'{i}: {addr} - {status}')
