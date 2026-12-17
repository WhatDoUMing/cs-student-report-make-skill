USE demo_inventory;

CREATE TABLE bins (
    bin_id INT PRIMARY KEY,
    capacity INT NOT NULL
);

CREATE TABLE items (
    item_id INT PRIMARY KEY,
    bin_id INT NOT NULL,
    FOREIGN KEY (bin_id) REFERENCES bins(bin_id)
);

SHOW CREATE TABLE items;
