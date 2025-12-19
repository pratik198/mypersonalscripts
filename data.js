db.chat_sessions.aggregate([
    {
      $match: {
        _id: {
          $gte: ObjectId("67bb69280000000000000000"),
          $lt: ObjectId("67e053280000000000000000")
        },
        "context_variables.language": "bn",
    "context_variables.DXLcircleID": { $in: [""] }
      }
    },
    {
      $group: {
        _id: "$psid" // or "$userId" if you have a separate user identifier
      }
    },
    {
      $count: "uniqueMarathiUsers"
    }
  ]);