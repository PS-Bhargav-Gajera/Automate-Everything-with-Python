SELECT 
	*
FROM 
	film;
-----------------------
SELECT 
	*
FROM 
	film_category;
---------------------
SELECT 
	*
FROM 
	category;
----------------------
SELECT 
	*
FROM
	inventory;

-----------------------
SELECT
	*
FROM
	rental;

---------------------------

SELECT
    c.name AS category,
    f.title,
    COUNT(r.rental_id) AS rentals,
    RANK() OVER (
        PARTITION BY c.name
        ORDER BY COUNT(r.rental_id) DESC
    ) AS rnk
FROM film AS f
INNER JOIN film_category AS fc
    ON f.film_id = fc.film_id
INNER JOIN category AS c
    ON fc.category_id = c.category_id
INNER JOIN inventory AS i
    ON f.film_id = i.film_id
INNER JOIN rental AS r
    ON i.inventory_id = r.inventory_id
GROUP BY
    c.name,
    f.title
ORDER BY
    c.name,
    rnk;


