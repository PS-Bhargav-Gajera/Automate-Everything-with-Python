select
    (
        select name
        from category
        where category.category_id = film_category.category_id
    ) as category,
    count(*) as film_count
from film_category
group by category_id
having COUNT(*) > 65
order by film_count DESC;



select 
	* 
from  
	category;
	