SELECT
	*
FROM
	film;

-------------------------------------

SELECT
	AVG(rental_rate)
FROM
	film;

--------------------------------------
SELECT
	MAX(rental_rate)
FROM
	film;
--------------------------------------

SELECT
	MIN(rental_rate)
FROM
	film;

-- higher than avg simple------------
SELECT
	title,
	rental_rate
FROM
	film
WHERE rental_rate >
	(
	SELECT AVG(rental_rate)
    FROM film
	)
ORDER BY film.rental_rate DESC;
-------------------------------------
SELECT 
	title,
	rental_rate
FROM
	film;