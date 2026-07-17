select  
    rating, 
    count(*) as film_count
from film
group by rating
order by film_count desc;