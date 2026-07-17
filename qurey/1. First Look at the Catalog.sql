select 
	title as "Film Title",
	rental_rate as "Daily Price"
from
	film,
	rental
order by 
	title 
asc
limit 10;