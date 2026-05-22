import { initializeApp } from "firebase/app";
import { getFirestore } from "firebase/firestore";

const firebaseConfig = {
  apiKey: "AIzaSyCD-p94xDRafn3ItFLK70huyrWMRVY_5Z4",
    authDomain: "kof-attendance.firebaseapp.com",
      projectId: "kof-attendance",
        storageBucket: "kof-attendance.firebasestorage.app",
          messagingSenderId: "453194794496",
            appId: "1:453194794496:web:b5a5261de95f3f50333ae5"
            };

            const app = initializeApp(firebaseConfig);
            export const db = getFirestore(app);