/**
 * Product information used by the inventory report.
 */
export interface ProductSpecification {
    [key: string]: string;
}
export interface ProductData {
    ProductID: string;
    ProductName: string;
    Description: string;
    SKU: string;
    Category: string;
    Price: number;
    Status: string;
    Units: number;
    Specifications: ProductSpecification;
}
export const productDetail: ProductData[] = [
    {
        ProductID: 'PRD-1001',
        ProductName: 'MacBook Pro 14',
        Description: 'M3 Pro Chip, 16GB RAM',
        SKU: 'MBP14-M3',
        Category: 'Laptop',
        Price: 2499,
        Status: 'In Stock',
        Units: 24,
        Specifications: {
            Display: '14.2-inch Liquid Retina XDR',
            Resolution: '3024 x 1964 pixels',
            Processor: 'Apple M3 Pro chip',
            Memory: '16GB Unified Memory',
            Storage: '512GB SSD',
            OS: 'macOS Sonoma'
        }
    },
    {
        ProductID: 'PRD-1002',
        ProductName: 'iPhone 15 Pro Max',
        Description: '256GB, Natural Titanium',
        SKU: 'IP15PM-256',
        Category: 'Smartphone',
        Price: 1199,
        Status: 'Low Stock',
        Units: 12,
        Specifications: {
            Display: '6.7-inch OLED',
            Processor: 'A17 Pro',
            Storage: '256GB',
            Camera: '48MP Triple Camera',
            Battery: 'Up to 29 hours video playback'
        }
    },
    {
        ProductID: 'PRD-1003',
        ProductName: 'AirPods Pro',
        Description: 'Second Generation, USB-C',
        SKU: 'APP2-USBC',
        Category: 'Audio',
        Price: 249,
        Status: 'In Stock',
        Units: 42,
        Specifications: {
            Chip: 'Apple H2',
            Connectivity: 'Bluetooth 5.3',
            Charging: 'USB-C and MagSafe',
            Battery: 'Up to 6 hours',
            Resistance: 'IP54 dust and water resistant'
        }
    },
    {
        ProductID: 'PRD-1004',
        ProductName: 'Dell XPS 15',
        Description: 'Intel Core i7, 16GB RAM',
        SKU: 'XPS15-I7',
        Category: 'Laptop',
        Price: 1799,
        Status: 'In Stock',
        Units: 18,
        Specifications: {
            Display: '15.6-inch OLED',
            Processor: 'Intel Core i7',
            Memory: '16GB DDR5',
            Storage: '1TB SSD',
            Graphics: 'NVIDIA GeForce RTX 4050',
            OS: 'Windows 11'
        }
    },
    {
        ProductID: 'PRD-1005',
        ProductName: 'iPad Pro 12.9',
        Description: 'M2 Chip, 256GB',
        SKU: 'IPP129-M2',
        Category: 'Tablet',
        Price: 1099,
        Status: 'Low Stock',
        Units: 9,
        Specifications: {
            Display: '12.9-inch Liquid Retina XDR',
            Processor: 'Apple M2 chip',
            Storage: '256GB',
            Camera: '12MP Wide and 10MP Ultra Wide',
            Connectivity: 'Wi-Fi 6E',
            Security: 'Face ID'
        }
    },
    {
        ProductID: 'PRD-1006',
        ProductName: 'Apple Watch Ultra 2',
        Description: '49mm Titanium Case',
        SKU: 'AWU2-49',
        Category: 'Wearable',
        Price: 799,
        Status: 'In Stock',
        Units: 21,
        Specifications: {
            Display: 'Always-On Retina LTPO OLED',
            Case: '49mm Titanium',
            Chip: 'Apple S9 SiP',
            Battery: 'Up to 36 hours',
            Resistance: '100m water resistant',
            Connectivity: 'GPS and Cellular'
        }
    }
];
