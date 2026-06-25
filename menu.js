/* ============================================
   KANHAIYA – Menu Page Script
   ============================================ */

/* ═══════════════════════════════════════════════
   SWEETS DATA — from Excel sheet
   zomatoLink : add actual Zomato item URL when ready
   swiggyLink : add actual Swiggy item URL when ready
   img        : add actual item image file path when ready
   ═══════════════════════════════════════════════ */
const SWEETS = {
  kaju: [
    { name: 'काजू बर्फी',            nameEn: 'Kaju Barfi',             price: '₹1160/kg · ₹20/pc',  emoji: '🪨', zomatoLink: ' https://link.zomato.com/xqzv/dshare?id=140805955c38dab64', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/ab/f5/a7/abf5a725a70fb931775a734d50b6e6e5.jpg' },
    { name: 'काजू केसर बर्फी',       nameEn: 'Kaju Kesar Barfi',       price: '₹1260/kg · ₹18/pc',  emoji: '🟡', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140806171c38da58a', swiggyLink: '#', img: 'https://i.pinimg.com/736x/f7/92/02/f7920265d7df2afa8e4baa98c4231ec1.jpg' },
    { name: 'काजू चॉकलेट बर्फी',    nameEn: 'Kaju Chocolate Barfi',   price: '₹1220/kg · ₹20/pc',  emoji: '🍫', zomatoLink: '#', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/c0/82/8e/c0828e12ba5f3bd2d9540ee061ca5f03.jpg' },
    { name: 'काजू रोल',              nameEn: 'Kaju Roll',              price: '₹1460/kg',            emoji: '🌀', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/27/93/a5/2793a5f6bc1eea80266cc4cb3ebf51ce.jpg' },
    { name: 'काजू पान',              nameEn: 'Kaju Paan',              price: '₹1360/kg',            emoji: '🍃', zomatoLink: 'https://zomato.onelink.me/xqzv/mkxzt5pz', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/58/5f/58/585f584977a1385acc70c921bfc712ba.jpg' },
    { name: 'काजू कलश',             nameEn: 'Kaju Kalash',            price: '₹1360/kg',            emoji: '🏺', zomatoLink: 'https://zomato.onelink.me/xqzv/827tuo6s', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/c5/db/74/c5db7499b152a304c010255657ac24d7.jpg' },
    { name: 'काजू पिस्ता रोल',      nameEn: 'Kaju Pista Roll',        price: '₹1460/kg',            emoji: '💚', zomatoLink: 'https://zomato.onelink.me/xqzv/4ywa2zck', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/c3/06/27/c3062705224815a6a2d5fbab2f5bf875.jpg' },
    { name: 'काजू गजक',             nameEn: 'Kaju Gajak',             price: '₹1460/kg',            emoji: '🍬', zomatoLink: 'https://zomato.onelink.me/xqzv/d4u1sr6u', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcS3kg4ikLxH7Nr0biffBEOHTI-8I84aH0LKZF06SG6eP4VmBIb2d4ygRs4&s=10' },
    { name: 'काजू गुजिया',          nameEn: 'Kaju Gujiya',            price: '₹1360/kg',            emoji: '🥮', zomatoLink: 'https://zomato.onelink.me/xqzv/qbz01hx3', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcTAHS2sS2un1CodH58IYZkBmyBAviD_gkufNbjscaas-qPYUzWM2uFS4mra&s=10' },
    { name: 'मेवा बाईट',            nameEn: 'Mewa Bite',              price: '₹1360/kg',            emoji: '🍪', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcSXeCiYS950zx9n5ciVLqP2xZR1VYVK--QkDNJ3__EErIWVw4ssIbGpTJol&s=10' },
    { name: 'चॉकलेट बाईट',         nameEn: 'Chocolate Bite',         price: '₹1460/kg',            emoji: '🍫', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140806233c38dabdb', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcQI55TJrU-W2sGk030NdA3FsyotpSCkS2y8w4pz2WqDkLsU0N8cyqaOLp4&s=10' },
    { name: 'काजू एप्पल',           nameEn: 'Kaju Apple',             price: '₹1260/kg',            emoji: '🍎', zomatoLink: 'https://zomato.onelink.me/xqzv/on3l73v6', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/99/b3/13/99b313b19435aadbbb2e6169b69ee172.jpg' },
    { name: 'काजू ड्राई फ्रूट कटोरी', nameEn: 'Kaju Dry Fruit Katori', price: '₹1380/kg',          emoji: '🥣', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140821029c38da0f4', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcRzUz3fWjExuVgtdTG9R5Jsc6Qpq0rq4l1s8tCUwsI3lwzmLIj5kohsbDE&s=10' },
    { name: 'काजू अंजीर केक',       nameEn: 'Kaju Anjeer Cake',       price: '₹1460/kg',            emoji: '🎂', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140821006c38daa02', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/95/38/08/95380804c5bcfa5466decf9901de296a.jpg' },
    { name: 'काजू डायमंड',          nameEn: 'Kaju Diamond',           price: '₹1460/kg',            emoji: '💎', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: '#', img: 'https://i.pinimg.com/736x/d4/38/b7/d438b70df9e5c97e759ade30902daf5f.jpg' },
    { name: 'काजू स्ट्रॉवेर्री',    nameEn: 'Kaju Strawberry',        price: '₹1260/kg',            emoji: '🍓', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140807655c38da847', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://www.shreemahalakshmisweets.com/_next/image?url=https%3A%2F%2Fsri-mahalaxmi-sweets-images.s3.eu-north-1.amazonaws.com%2Fproductimages%2Fkaju_strawberry.webp&w=750&q=75' },
    { name: 'काजू बर्फी सुगरफ्री',  nameEn: 'Kaju Barfi Sugar Free',  price: '₹1320/kg',            emoji: '🌿', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/65/16/50/651650ca66f0ec6f932161604233cc2c.jpg' },
    { name: 'काजू ड्राई फ्रूट लड्डू',  nameEn: 'Kaju Dry Fruit Laddu',   price: '₹1560/kg',            emoji: '🟤', zomatoLink: 'https://zomato.onelink.me/xqzv/upk7odmg', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/5a/b8/49/5ab849f753ea10b3a46b8909c6f82455.jpg' },
  ],
  khoya: [
    { name: 'बादाम बाटी',           nameEn: 'Badam Bati',             price: '₹660/kg',             emoji: '🟤', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140993673c38da772', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://cdn.shopify.com/s/files/1/0675/1656/3613/files/Badam_Gurh_Mishtee_Bati.jpg?v=1723006779' },
    { name: 'बीकानेरी बर्फी',       nameEn: 'Bikaneri Barfi',         price: '₹620/kg',             emoji: '🍬', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140993823c38daaf9', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/8a/2f/b7/8a2fb72c0a0d7e23b64939aec0c602b4.jpg' },
    { name: 'चॉकलेट बर्फी',        nameEn: 'Chocolate Barfi',        price: '₹660/kg',             emoji: '🍫', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140806233c38dabdb', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/35/da/dd/35dadd5cab686efcaf0f0b4f47199920.jpg' },
    { name: 'खीर कदम',              nameEn: 'Kheer Kadam',            price: '₹680/kg',             emoji: '⚪', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/bf/0d/0a/bf0d0a8a93927f0b2868f6073a6a2da9.jpg' },
    { name: 'खोया बादाम बर्फी',    nameEn: 'Khoya Badam Barfi',      price: '₹680/kg',             emoji: '🟤', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/78/77/49/78774942b47d533ce1842dd5f6f26616.jpg' },
    { name: 'मलाई बर्फी',          nameEn: 'Malai Barfi',            price: '₹760/kg',             emoji: '🤍', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/35/a6/55/35a655a858b17aab448114a9cf6d9b81.jpg' },
    { name: 'खोया काजू बर्फी',     nameEn: 'Khoya Kaju Barfi',       price: '₹640/kg',             emoji: '🪨', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/91/07/7e/91077e138c6e51a02f67b0670596340e.jpg' },
    { name: 'खोया केसर बर्फी',     nameEn: 'Khoya Kesar Barfi',      price: '₹660/kg',             emoji: '🟡', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/3d/f1/20/3df1208a101ee994ad0520db9e9859c9.jpg' },
    { name: 'खोया पाकीजा',         nameEn: 'Khoya Pakiza',           price: '₹680/kg',             emoji: '✨', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcRTAps0SU0NNfPJUFa3Ry2AFbs3Rfh8rYBvLGkFVf8a1d8JffxUZTnELBw&s=10' },
    { name: 'खोया सैंडविच',        nameEn: 'Khoya Sandwich',         price: '₹690/kg',             emoji: '🥪', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140993991c38da223', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcQIvOocRJ5b9xz7uUlMOPSoutj6s-7sF0RpCkrYz7dg7T6sdAzYoL0NvDd1&s=10' },
    { name: 'मलाई पेड़ा',          nameEn: 'Malai Peda',             price: '₹680/kg',             emoji: '🟤', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/bb/72/44/bb7244dcfc10c7c3711de19b47568838.jpg' },
    { name: 'मथुरा पेड़ा',         nameEn: 'Mathura Peda',           price: '₹580/kg',             emoji: '🟤', zomatoLink: 'https://zomato.onelink.me/xqzv/545fk0xf', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/7d/30/9b/7d309bf501c62c3168d85f71d3b33c84.jpg' },
    { name: 'केसर पेड़ा',          nameEn: 'Kesar Peda',             price: '₹680/kg',             emoji: '🟡', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/42/a2/9f/42a29f8b12df5eca204191ba6ba8907f.jpg' },
    { name: 'मावा बाटी',           nameEn: 'Mawa Bati',              price: '₹580/kg',             emoji: '🍡', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/0f/09/5a/0f095a27aabf1e3b4f81e5fe26a5f4d5.jpg' },
    { name: 'मिल्क केक',           nameEn: 'Milk Cake',              price: '₹660/kg',             emoji: '🎂', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/08/a5/47/08a5470c6dc4fe1f2a420e4b7055c6b7.jpg' },
    { name: 'रसकदम',               nameEn: 'Raskadam',               price: '₹710/kg · ₹35/pc',   emoji: '⚪', zomatoLink: 'https://zomato.onelink.me/xqzv/ul5a1016', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/236x/85/ba/57/85ba57487b050cab431110c8b777e7c3.jpg' },
    { name: 'खोया रोल',            nameEn: 'Khoya Roll',             price: '₹660/kg',             emoji: '🌀', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://5.imimg.com/data5/RD/SB/MY-3273055/khoya-roll-500x500.jpg' },
    { name: 'खोया पिस्ता बर्फी',  nameEn: 'Khoya Pista Barfi',      price: '₹680/kg',             emoji: '💚', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/62/b4/91/62b49103b3560f1830c3f6b2e29aaae6.jpg' },
    { name: 'बटर बर्फी',           nameEn: 'Butter Barfi',           price: '₹760/kg',             emoji: '🧈', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/d1/0c/6d/d10c6d02e36e7095c0d72639b3afc5dd.jpg' },
    { name: 'कलाकंद',              nameEn: 'Kalakand',               price: '₹710/kg',             emoji: '🟤', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140994239c38da538', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/a0/cb/84/a0cb847441d44ef673e5f3f0cf48236d.jpg' },
  ],
  ghee: [
    { name: 'बेसन गजक',            nameEn: 'Besan Gajak',            price: '₹690/kg · ₹32/pc',   emoji: '🟡', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcT-cgoPkt_DzdnsMte7SEEysVTP3R34tcXptXW6YZ2AzolrEkiaI9HXdfw&s=10' },
    { name: 'बेसन लड्डू',          nameEn: 'Besan Ladoo',            price: '₹690/kg · ₹35/pc',   emoji: '🟤', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/c1/2a/eb/c12aeb2e2e15960673edbdd88e68663d.jpg' },
    { name: 'चन्द्रकला',           nameEn: 'Chandrakala',            price: '₹660/kg · ₹35/pc',   emoji: '🌙', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/9b/a0/e4/9ba0e4d0fb780cc20ca0b2980d61d6a3.jpg' },
    { name: 'गुजिया',              nameEn: 'Gujiya',                 price: '₹660/kg · ₹35/pc',   emoji: '🥮', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/30/d2/fa/30d2faa019bf820e00274a85031b4196.jpg' },
    { name: 'ड्राई गुजिया',        nameEn: 'Dry Gujiya',             price: '₹760/kg',             emoji: '🥮', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/da/d1/85/dad1858ad1ff084a8764d6456af5c4c6.jpg' },
    { name: 'छेना जलेबी',          nameEn: 'Chhena Jalebi',          price: '₹580/kg · ₹35/pc',   emoji: '🍩', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/65/63/46/656346078f199b662a397c46c0920bef.jpg' },
    { name: 'गाजर हलवा',           nameEn: 'Gajar Halwa',            price: '₹660/kg · ₹66/100gm',emoji: '🥕', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/236x/ad/d7/59/add7595176b132830f246a4471e1e8bb.jpg' },
    { name: 'घी बूंदी',            nameEn: 'Ghee Boondi',            price: '₹600/kg · ₹60/100gm',emoji: '🟡', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/27/9f/12/279f12c9259143172fbf80927b3c0fb5.jpg' },
    { name: 'घी जलेबी',            nameEn: 'Ghee Jalebi',            price: '₹500/kg · ₹50/100gm',emoji: '🍩', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/9f/01/8c/9f018c9701686f9eccbddc5dec995e4e.jpg' },
    { name: 'गोंड लड्डू',          nameEn: 'Gond Ladoo',             price: '₹760/kg · ₹35/pc',   emoji: '🟤', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/d3/9a/32/d39a32bce0b387446f8665e8aca12bbd.jpg' },
    { name: 'इमरती',               nameEn: 'Imarti',                 price: '₹600/kg · ₹35/pc',   emoji: '🍩', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/39/91/09/3991090393fb25206f561f46c1dcfac3.jpg' },
    { name: 'कन्हैया स्पेशल जामुन',nameEn: 'Kanhaiya Special Jamun', price: 'Kanhaiya Special · ₹40/pc', emoji: '⭐', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/1f/17/3a/1f173a246717b982862c0060b5bdc5dc.jpg' },
    { name: 'लम्बा जामुन',         nameEn: 'Lamba Jamun',            price: 'Kanhaiya Special · ₹30/pc', emoji: '🟤', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/a9/8e/73/a98e73c78327e61b890cb3e01909e9e3.jpg' },
    { name: 'मालपुआ',              nameEn: 'Malpua',                 price: '₹40/pc',              emoji: '🥞', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/66/8a/6e/668a6e80c0a2899ca16405a6c7ed76cd.jpg' },
    { name: 'मूंग दाल हलवा',      nameEn: 'Moong Dal Halwa',        price: '₹680/kg',             emoji: '🟡', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/e6/be/5c/e6be5c23aa522817871f7420cdc8af2c.jpg' },
    { name: 'मूंग दाल बर्फी',     nameEn: 'Moong Dal Barfi',        price: '₹690/kg',             emoji: '🟡', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/ae/44/c0/ae44c05fde23ffe338d087334e00c575.jpg' },
    { name: 'पतिशा',               nameEn: 'Patisha',                price: '₹690/kg',             emoji: '✨', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcSECqCfdxVpPZRK7RhU7n0K-atuSsvOdUerQHVyBVq_uw&s=10' },
    { name: 'मिनी जामुन',          nameEn: 'Mini Jamun',             price: '₹690/kg',             emoji: '🟤', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/40/91/be/4091be24ca796db4d9b56629860ffcd8.jpg' },
    { name: 'गुलाब जामुन',         nameEn: 'Gulab Jamun',            price: '₹660/kg · ₹35/pc',   emoji: '🟤', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/3a/be/47/3abe47631a81db307696c968b1b0b3be.jpg' },
    { name: 'बालूशाही',            nameEn: 'Balushahi',              price: '₹660/kg · ₹35/pc',   emoji: '🍪', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/da/27/49/da27494db1dd1e43b96ef3fe09ce8e1b.jpg' },
    { name: 'केसर गुजिया',         nameEn: 'Kesar Gujiya',           price: '₹690/kg · ₹36/pc',   emoji: '🥮', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/8a/0a/99/8a0a9944272704a8facaa66a7b9edee1.jpg' },
    { name: 'सोन पापड़ी',          nameEn: 'Soan Papdi',              price: '₹710/kg',             emoji: '🌟', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/06/b4/b7/06b4b7492ce010d7dc9a89503a130f0c.jpg' },
    { name: 'कोकोनट लड्डू',       nameEn: 'Coconut Ladoo',          price: '₹560/kg',             emoji: '🥥', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/20/87/d5/2087d56db6be1553ebfc6bf9a6a4a0d2.jpg' },
    { name: 'डोढ़ा बर्फी',         nameEn: 'Dodha Barfi',            price: '₹680/kg',             emoji: '🟤', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/00/92/f2/0092f29ad126293e276df73c49feba82.jpg' },
    { name: 'कोकोनट मिल्क',       nameEn: 'Coconut Milk',           price: '₹580/kg',             emoji: '🥛', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/1a/79/a9/1a79a9fb98fb856ae3278a7cbdddc8a2.jpg' },
  ],
  chhena: [
    { name: 'रोसोगुल्ला',          nameEn: 'Rasgulla',               price: '₹15/pc',              emoji: '⚪', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140995135c38da46e', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/31/fb/61/31fb61d23d041061c567d304d80b36b2.jpg' },
    { name: 'रसमलाई',              nameEn: 'Rasmalai',               price: '₹35/pc',              emoji: '🍮', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/dc/63/70/dc6370adc4f21c529c87bc1390e73c17.jpg' },
    { name: 'मलाई रोल',            nameEn: 'Malai Roll',             price: '₹60/pc',              emoji: '🌀', zomatoLink: ' https://zomato.onelink.me/xqzv/dkr8n33i', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/236x/58/c7/7b/58c77b1e3a4bacaeb018ef26deb6e0a5.jpg' },
    { name: 'रसमाधुरी',            nameEn: 'Rasmadhuri',             price: '₹50/pc',              emoji: '🍮', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140995150c38da521', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://5.imimg.com/data5/ANDROID/Default/2025/9/543193498/IM/ZE/SO/140860624/prod-20250908-085125773536867064890894-jpg.jpg' },
    { name: 'छेना पाइस',           nameEn: 'Chhena Payesh',          price: '₹690/kg · ₹70/plate', emoji: '🍮', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/7b/99/b5/7b99b575e86bfb437ee6c7deb88f28a9.jpg' },
    { name: 'बेलग्रामी',           nameEn: 'Belgrami',               price: '₹490/kg',             emoji: '⚪', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcTreDubho2B3RnrqvCpPTL9O4cXDjGTZDPJMY7miJY2XdkBB0n3iLpHngs&s=10' },
    { name: 'छेना रोल',            nameEn: 'Chhena Roll',            price: '₹680/kg · ₹35/pc',   emoji: '🌀', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcQmCBoegciFXo28VxuSUpNsGTuitgDCnAxCrVWOEewPpkH8Frj0KyglIXn9&s=10' },
    { name: 'छेना टोस्ट',          nameEn: 'Chhena Toast',           price: '₹660/kg · ₹35/pc',   emoji: '🍞', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcRj4SGy-Y84mrk3jJGKgDyJlBl7Mt5JvnYh3rc__GTWSnMOWZqw8ftxJuW-&s=10' },
    { name: 'गुड़ रोसोगुल्ला',    nameEn: 'Gud Rasgulla',           price: '₹25/pc',              emoji: '🟤', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/88/49/e0/8849e05ff6e1eb067f7ddc9bc4653f80.jpg' },
    { name: 'फ्रूट कप',            nameEn: 'Fruit Cup',              price: '₹40/plate',           emoji: '🍓', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/cf/41/0f/cf410ff64f3e131d6236f3d5c7b8654b.jpg' },
    { name: 'मलाई चमचम',           nameEn: 'Malai Chamcham',         price: '₹600/kg · ₹35/pc',   emoji: '🍮', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/1200x/cf/e0/7c/cfe07c99d43322ed43d72fbc918a96c3.jpg' },
    { name: 'मलाई चोप',            nameEn: 'Malai Chop',             price: '₹620/kg · ₹35/pc',   emoji: '🍮', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.ytimg.com/vi/UX16V3Voza0/sddefault.jpg' },
    { name: 'हीरामनी',             nameEn: 'Hiramani',               price: '₹660/kg · ₹36/pc',   emoji: '💎', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcQvU13rdbAxN3npO96mTkCqjkq11wjkGvSj8-FpJ5zMfN7A2_-f-rr_hUz3&s=10' },
    { name: 'पाकीजा',              nameEn: 'Pakiza',                 price: '₹680/kg · ₹36/pc',   emoji: '✨', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcRnvveb0PLpJ1f12uH8KM03j9fjDpvmtkgZLUMY8fXVFsJK5lte_bQdKGE&s=10' },
    { name: 'परवल मिठाई',          nameEn: 'Parwal Mithai',          price: '₹760/kg · ₹60/pc',   emoji: '🫑', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcQo2ssOF659h0Lx-rEc4ekKPsRlbG6bsrOEA_fTfDwejX_Z5N20nb_GY4dq&s=10' },
    { name: 'रसभरी',               nameEn: 'Rasbhari',               price: '₹490/kg',             emoji: '🍒', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcQaDLFkf_SBoLnaN_dN9wNYWwU2DSyiRi-fQGTPl0aGuk7krZeH_uH72jg&s=10' },
    { name: 'शुगर फ्री कलाकंद',   nameEn: 'Sugar Free Kalakand',    price: '₹780/kg · ₹78/100gm',emoji: '🌿', zomatoLink: 'https://link.zomato.com/xqzv/dshare?id=140995348c38daf04', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/a0/cb/84/a0cb847441d44ef673e5f3f0cf48236d.jpg' },
    { name: 'गुड़ छेना पाइस',     nameEn: 'Gud Chhena Payesh',      price: '₹50/cup',             emoji: '🍮', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/a1/8b/a1/a18ba11298c9846d0c9aa7171d278b9b.jpg' },
    { name: 'मिस्टी दही',          nameEn: 'Mishti Doi',             price: 'Ask in shop',         emoji: '🫙', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/04/e0/90/04e090e5d25f62e1cd70a9ff1ca7168b.jpg' },
    { name: 'संदेश',               nameEn: 'Sandesh',                price: '₹620/kg',             emoji: '⚪', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://cdn1.foodviva.com/static-content/food-images/bengali-recipes/sandesh-sondesh/sandesh-sondesh.jpg' },
  ],
  refined: [
    { name: 'रिफाइंड लड्डू',      nameEn: 'Refined Ladoo',          price: '₹360/kg',             emoji: '🟡', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/4e/65/3e/4e653eade20cc6dcb52372ffdc6fd45c.jpg' },
    { name: 'रिफाइंड बूँदी',      nameEn: 'Refined Boondi',         price: '₹220/kg',             emoji: '🟡', zomatoLink: 'https://www.zomato.com/patna/kanhaiya-sweets-snacks-hajipur', swiggyLink: 'https://www.swiggy.com/city/patna/kanhaiya-sweets-hajipur-rest1307759', img: 'https://i.pinimg.com/736x/87/d8/9b/87d89bf89320e22dfe189ac98f47e657.jpg' },
  ]
};

/* ── Build card HTML ── */
function buildCard(item) {
  const imgHtml = item.img
    ? `<img src="${item.img}" alt="${item.nameEn}" loading="lazy" />`
    : `<span class="sweet-placeholder-emoji">${item.emoji}</span>
       <span class="sweet-placeholder-txt">Image coming soon</span>`;

  const hasZomato = item.zomatoLink && item.zomatoLink !== '#';
  const hasSwiggy = item.swiggyLink && item.swiggyLink !== '#';

  const zomatoBtn = `<a class="sweet-order-btn sweet-order-btn--zomato"
      ${hasZomato ? `href="${item.zomatoLink}" target="_blank" rel="noopener noreferrer"` : 'aria-disabled="true"'}
      aria-label="${item.nameEn} – Order on Zomato">
      <svg width="9" height="9" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><circle cx="12" cy="12" r="10"/></svg>
      Zomato
    </a>`;

  const swiggyBtn = `<a class="sweet-order-btn sweet-order-btn--swiggy"
      ${hasSwiggy ? `href="${item.swiggyLink}" target="_blank" rel="noopener noreferrer"` : 'aria-disabled="true"'}
      aria-label="${item.nameEn} – Order on Swiggy">
      <svg width="9" height="9" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><circle cx="12" cy="12" r="10"/></svg>
      Swiggy
    </a>`;

  return `<div class="sweet-card"
      role="article"
      data-name="${item.name.toLowerCase()} ${item.nameEn.toLowerCase()}">
    <div class="sweet-img-wrap">
      ${imgHtml}
    </div>
    <div class="sweet-body">
      <div class="sweet-name">${item.name}</div>
      <div class="sweet-price">${item.nameEn} · <strong>${item.price}</strong></div>
      <div class="sweet-order-row">
        ${zomatoBtn}
        ${swiggyBtn}
      </div>
    </div>
  </div>`;
}

/* ── Inject cards into grids ── */
function renderAll() {
  ['kaju', 'khoya', 'ghee', 'chhena', 'refined'].forEach(cat => {
    const grid = document.getElementById('grid-' + cat);
    if (grid) grid.innerHTML = SWEETS[cat].map(buildCard).join('');
  });
}

/* ── Tab switching ── */
let currentCat = 'all';
function switchTab(cat) {
  currentCat = cat;
  document.querySelectorAll('.cat-tab').forEach(t => {
    const active = t.dataset.cat === cat;
    t.classList.toggle('active', active);
    t.setAttribute('aria-selected', active);
  });
  document.querySelectorAll('.cat-section').forEach(s => {
    if (cat === 'all') {
      s.classList.add('visible');
    } else {
      s.classList.toggle('visible', s.dataset.section === cat);
    }
  });
  clearSearch();
}

/* ── Clear search ── */
function clearSearch() {
  document.getElementById('menuSearch').value = '';
  document.querySelectorAll('.sweet-card').forEach(c => c.style.display = '');
  document.querySelectorAll('.cat-section').forEach(s => {
    if (currentCat === 'all' || s.dataset.section === currentCat) {
      s.classList.add('visible');
    }
  });
  document.getElementById('noResults').classList.remove('visible');
}

/* ── Search ── */
document.getElementById('menuSearch').addEventListener('input', function () {
  const q = this.value.trim().toLowerCase();
  if (!q) { clearSearch(); return; }

  document.querySelectorAll('.cat-section').forEach(s => s.classList.add('visible'));
  document.querySelectorAll('.cat-tab').forEach(t => t.classList.remove('active'));

  let totalVisible = 0;
  document.querySelectorAll('.sweet-card').forEach(card => {
    const match = card.dataset.name && card.dataset.name.includes(q);
    card.style.display = match ? '' : 'none';
    if (match) totalVisible++;
  });

  document.getElementById('noResults').classList.toggle('visible', totalVisible === 0);
});

/* ── URL param auto-tab ── */
function initFromURL() {
  const params = new URLSearchParams(window.location.search);
  const cat = params.get('cat');
  if (cat && ['kaju', 'khoya', 'ghee', 'chhena', 'refined', 'all'].includes(cat)) {
    switchTab(cat);
    const tab = document.querySelector(`.cat-tab[data-cat="${cat}"]`);
    if (tab) tab.scrollIntoView({ inline: 'center', behavior: 'smooth' });
  }
}

/* ── Tab click listeners ── */
document.querySelectorAll('.cat-tab').forEach(tab => {
  tab.addEventListener('click', () => switchTab(tab.dataset.cat));
});

/* ── Hamburger ── */
const hamburger = document.getElementById('hamburger');
const navLinks  = document.getElementById('navLinks');
hamburger.addEventListener('click', () => {
  const open = navLinks.classList.toggle('open');
  hamburger.classList.toggle('active', open);
  hamburger.setAttribute('aria-expanded', open);
});

/* ── Init ── */
renderAll();
initFromURL();
